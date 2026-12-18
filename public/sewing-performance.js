(function () {
  var rows = [];
  var lastError = "";
  var activeView = "production";
  var requiredSheets = ["INPUT_ACTUAL", "INPUT_PLAN", "INPUT_JAM", "PLAN_MP", "PLAN_JAM", "SETUP"];

  function n(v) { if (v === null || v === undefined || v === "") return null; var x = Number(v); return Number.isFinite(x) ? x : null; }
  function fmt(v, digits) { return Number(v || 0).toLocaleString("en-US", { maximumFractionDigits: digits === undefined ? 0 : digits }); }
  function pct(a, b) { return b > 0 ? a / b * 100 : 0; }
  function dateText(y, m, d) { return [y, String(m).padStart(2, "0"), String(d).padStart(2, "0")].join("-"); }
  function dateCell(cell) {
    if (!cell) return null;
    var v = cell.v;
    if (v instanceof Date && !isNaN(v.getTime())) return dateText(v.getFullYear(), v.getMonth() + 1, v.getDate());
    if (typeof v === "number" && window.XLSX && XLSX.SSF) {
      var dc = XLSX.SSF.parse_date_code(v);
      if (dc && dc.y && dc.m && dc.d) return dateText(dc.y, dc.m, dc.d);
    }
    if (typeof v === "string") {
      var s = v.trim();
      var iso = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
      if (iso) return dateText(Number(iso[1]), Number(iso[2]), Number(iso[3]));
      var dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
      if (dmy) return dateText(Number(dmy[3]), Number(dmy[2]), Number(dmy[1]));
    }
    return null;
  }
  function cellValue(sheet, row, col) {
    var cell = sheet[XLSX.utils.encode_cell({ r: row - 1, c: col - 1 })];
    return cell && cell.v !== undefined ? cell.v : null;
  }
  function cellNumber(sheet, row, col) { return n(cellValue(sheet, row, col)); }
  function escapeHtml(v) { return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) { return ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]; }); }

  function parseWorkbook(file) {
    if (!window.XLSX) throw new Error("Excel parser is not loaded. Please refresh the page and try again.");
    return file.arrayBuffer().then(function (buffer) {
      var wb = XLSX.read(buffer, { type: "array", cellDates: true, cellFormula: true });
      var missing = requiredSheets.filter(function (name) { return !wb.Sheets[name]; });
      if (missing.length) throw new Error("Required sheet missing: " + missing.join(", "));
      var setup = wb.Sheets.SETUP;
      var actual = wb.Sheets.INPUT_ACTUAL;
      var plan = wb.Sheets.INPUT_PLAN;
      var jam = wb.Sheets.INPUT_JAM;
      var mp = wb.Sheets.PLAN_MP;
      var planJam = wb.Sheets.PLAN_JAM;
      var commonSmv = cellNumber(setup, 57, 3);
      if (!commonSmv || commonSmv <= 0) throw new Error("SETUP!C57 (average SMV) is missing or invalid.");

      var chiefs = {};
      for (var cr = 11; cr <= 14; cr++) {
        var chiefName = cellValue(setup, cr, 7);
        var chiefRemark = cellValue(setup, cr, 8);
        if (chiefName) chiefs[String(chiefName).trim()] = chiefRemark || "";
      }

      var lineDefs = [];
      for (var lr = 11; lr <= 27; lr++) {
        var code = cellValue(setup, lr, 2);
        if (code === null || code === "") continue;
        var chief = cellValue(setup, lr, 3);
        var lineSmv = cellNumber(setup, lr, 5) || commonSmv;
        lineDefs.push({
          code: String(code).trim(),
          chief: chief ? String(chief).trim() : "",
          smv: lineSmv,
          line_remarks: cellValue(setup, lr, 6) || "",
          chief_remarks: chiefs[String(chief || "").trim()] || ""
        });
      }
      if (lineDefs.length !== 17) throw new Error("SETUP must contain exactly 17 production lines (rows 11–27). Found: " + lineDefs.length + ".");

      var parsed = [];
      var dates = [];
      for (var r = 6; r <= 32; r++) {
        var date = dateCell(actual[XLSX.utils.encode_cell({ r: r - 1, c: 1 })]);
        if (!date) continue;
        dates.push(date);
        for (var i = 0; i < lineDefs.length; i++) {
          var col = 5 + i;
          var def = lineDefs[i];
          var av = cellNumber(actual, r, col);
          var pv = cellNumber(plan, r, col);
          var ah = cellNumber(jam, r, col);
          var ph = cellNumber(planJam, r, col);
          var manpower = cellNumber(mp, r, col);
          parsed.push({
            production_date: date,
            line_code: def.code,
            chief: def.chief,
            actual_output: av === null ? null : Math.round(av),
            plan_output: pv === null ? null : Math.round(pv),
            actual_working_hours: ah,
            planned_working_hours: ph,
            planned_manpower: manpower,
            smv: def.smv,
            line_remarks: def.line_remarks ? String(def.line_remarks) : null,
            chief_remarks: def.chief_remarks ? String(def.chief_remarks) : null,
            source_file: file.name
          });
        }
      }
      if (dates.length < 1) throw new Error("No valid production dates found in INPUT_ACTUAL!B6:B32.");
      var uniqueDates = Array.from(new Set(dates));
      if (uniqueDates.length !== dates.length) throw new Error("Duplicate production dates found in INPUT_ACTUAL.");
      var validActuals = parsed.filter(function (x) { return x.actual_output !== null; }).length;
      if (!validActuals) throw new Error("No numeric actual output found in INPUT_ACTUAL. Blank cells are treated as not reported.");
      return {
        rows: parsed,
        dates: uniqueDates.sort(),
        lineCount: lineDefs.length,
        reportedCount: validActuals,
        month: uniqueDates[0].slice(0, 7)
      };
    });
  }

  function mergeRows(incoming, existing) {
    var old = existing || {};
    var merged = Object.assign({}, incoming);
    ["actual_output", "plan_output", "actual_working_hours", "planned_working_hours", "planned_manpower"].forEach(function (key) {
      if (merged[key] === null && old[key] !== null && old[key] !== undefined) merged[key] = old[key];
    });
    ["chief", "line_remarks", "chief_remarks"].forEach(function (key) {
      if (!merged[key] && old[key]) merged[key] = old[key];
    });
    return merged;
  }

  function importWorkbook(file, status, button) {
    if (!["admin", "ie"].includes(role) || !session || !session.user) {
      status.textContent = "Please sign in with an existing IE or admin account.";
      return Promise.resolve();
    }
    button.disabled = true;
    status.textContent = "Reading workbook and validating sheet structure...";
    return parseWorkbook(file).then(async function (parsed) {
      var dates = parsed.dates;
      var start = dates[0];
      var end = dates[dates.length - 1];
      status.textContent = "Checking existing records before merging...";
      var existingResult = await db.from("sewing_performance_daily").select("*").gte("production_date", start).lte("production_date", end);
      if (existingResult.error) throw existingResult.error;
      var existingMap = {};
      (existingResult.data || []).forEach(function (r) { existingMap[r.production_date + "|" + r.line_code] = r; });
      var stamp = new Date().toISOString();
      var payload = parsed.rows.map(function (r) {
        var merged = mergeRows(r, existingMap[r.production_date + "|" + r.line_code]);
        merged.updated_by = session.user.id;
        merged.updated_at = stamp;
        return merged;
      });
      status.textContent = "Saving " + fmt(payload.length) + " line-date records...";
      for (var i = 0; i < payload.length; i += 150) {
        var result = await db.from("sewing_performance_daily").upsert(payload.slice(i, i + 150), { onConflict: "production_date,line_code" });
        if (result.error) throw result.error;
      }
      await load();
      refreshTV();
      status.textContent = "Import successful: " + fmt(payload.length) + " records · " + dates[0] + " to " + dates[dates.length - 1] + " · " + fmt(parsed.reportedCount) + " actual entries. Existing values are preserved when the new workbook cell is blank.";
    }).catch(function (error) {
      console.error("Sewing Performance import failed:", error);
      status.textContent = "Import stopped. If saving had already started, earlier batches may have been saved; verify Data Status before retrying. " + (error && error.message ? error.message : String(error));
    }).finally(function () {
      button.disabled = false;
    });
  }

  async function load() {
    try {
      var next = [];
      var from = 0;
      while (true) {
        var result = await db.from("sewing_performance_daily").select("*").order("production_date", { ascending: true }).order("line_code", { ascending: true }).range(from, from + 999);
        if (result.error) throw result.error;
        var page = result.data || [];
        next = next.concat(page);
        if (page.length < 1000) break;
        from += 1000;
      }
      var changed = signatureOf(next) !== signatureOf(rows);
      rows = next;
      lastError = "";
      return changed;
    } catch (error) {
      lastError = error && error.message ? error.message : String(error);
      console.warn("Sewing Performance data load failed:", lastError);
      return false;
    }
  }
  function signatureOf(data) {
    if (!data || !data.length) return "0";
    var last = data.reduce(function (m, r) { return r.updated_at > m ? r.updated_at : m; }, "");
    return data.length + "|" + last;
  }
  function signature() { return signatureOf(rows); }

  function aggregate(data) {
    var out = { actual: 0, plan: 0, earned: 0, avail: 0, planEarned: 0, planAvail: 0, mpHours: 0 };
    data.forEach(function (r) {
      var a = n(r.actual_output);
      if (a === null) return;
      var p = n(r.plan_output) || 0;
      var smv = n(r.smv) || 0;
      var mp = n(r.planned_manpower) || 0;
      var ah = n(r.actual_working_hours) || 0;
      var ph = n(r.planned_working_hours) || 0;
      out.actual += a;
      out.plan += p;
      out.earned += a * smv;
      out.avail += mp * ah * 60;
      out.planEarned += p * smv;
      out.planAvail += mp * ph * 60;
      out.mpHours += mp * ah;
    });
    out.achievement = pct(out.actual, out.plan);
    out.efficiency = pct(out.earned, out.avail);
    out.planEfficiency = pct(out.planEarned, out.planAvail);
    out.productivity = out.mpHours > 0 ? out.actual / out.mpHours : 0;
    return out;
  }

  function tvSectionHtml() {
    var actualRows = rows.filter(function (r) { return r.actual_output !== null && r.actual_output !== undefined; });
    if (!actualRows.length) {
      return '<div class="sp-empty"><div class="sp-empty-mark">SP</div><h2>SEWING PERFORMANCE</h2><p>No Sewing Performance workbook has been uploaded yet.</p><small>Sign in with an existing IE/admin account, open the Sewing Performance menu, and upload the monthly Excel workbook.</small></div>';
    }
    var latest = actualRows.reduce(function (m, r) { return r.production_date > m ? r.production_date : m; }, "");
    var month = latest.slice(0, 7);
    var mtdRows = actualRows.filter(function (r) { return String(r.production_date).slice(0, 7) === month; });
    var dailyRows = mtdRows.filter(function (r) { return r.production_date === latest; });
    var mtd = aggregate(mtdRows);
    var daily = aggregate(dailyRows);
    var lineMap = {};
    mtdRows.forEach(function (r) {
      if (!lineMap[r.line_code]) lineMap[r.line_code] = { code: r.line_code, chief: r.chief || "Unassigned", rows: [] };
      lineMap[r.line_code].rows.push(r);
    });
    var lineStats = Object.keys(lineMap).map(function (k) {
      var x = lineMap[k], a = aggregate(x.rows);
      return Object.assign(x, a, { variance: a.actual - a.plan });
    }).sort(function (a, b) { return a.code.localeCompare(b.code, undefined, { numeric: true }); });
    var chiefs = {};
    lineStats.forEach(function (x) {
      if (!chiefs[x.chief]) chiefs[x.chief] = [];
      chiefs[x.chief] = chiefs[x.chief].concat(x.rows);
    });
    var chiefStats = Object.keys(chiefs).map(function (name) { return { name: name, stats: aggregate(chiefs[name]) }; }).sort(function (a, b) { return b.stats.actual - a.stats.actual; });
    var maxLine = Math.max(1, ...lineStats.map(function (x) { return Math.max(x.actual, x.plan); }));
    var lineBars = lineStats.map(function (x) {
      var achColor = x.achievement >= 100 ? "#279b7c" : x.achievement >= 90 ? "#d09a45" : "#cf727b";
      return '<div class="sp-bar-row"><b>' + escapeHtml(x.code) + '</b><div class="sp-dual-track"><span class="sp-plan-bar" style="width:' + Math.min(100, x.plan / maxLine * 100) + '%"></span><span class="sp-actual-bar" style="width:' + Math.min(100, x.actual / maxLine * 100) + '%"></span></div><strong style="color:' + achColor + '">' + fmt(x.achievement, 1) + '%</strong><small>' + fmt(x.actual) + ' / ' + fmt(x.plan) + '</small></div>';
    }).join("");
    var maxChief = Math.max(1, ...chiefStats.map(function (x) { return Math.max(x.stats.actual, x.stats.plan); }));
    var chiefBars = chiefStats.map(function (x) {
      return '<div class="sp-chief-row"><div><b>' + escapeHtml(x.name) + '</b><small>' + fmt(x.stats.actual) + ' / ' + fmt(x.stats.plan) + ' pcs</small></div><div class="sp-dual-track"><span class="sp-plan-bar" style="width:' + Math.min(100, x.stats.plan / maxChief * 100) + '%"></span><span class="sp-actual-bar" style="width:' + Math.min(100, x.stats.actual / maxChief * 100) + '%"></span></div><strong>' + fmt(x.stats.achievement, 1) + '%</strong></div>';
    }).join("");
    var dates = Array.from(new Set(mtdRows.map(function (r) { return r.production_date; }))).sort().slice(-12);
    var dailyStats = dates.map(function (d) { return { date: d, stats: aggregate(mtdRows.filter(function (r) { return r.production_date === d; })) }; });
    var maxDay = Math.max(1, ...dailyStats.map(function (x) { return Math.max(x.stats.actual, x.stats.plan); }));
    var dailyBars = dailyStats.map(function (x) {
      var day = Number(x.date.slice(8, 10));
      return '<div class="sp-day-col"><div class="sp-day-bars"><span class="sp-day-plan" style="height:' + Math.max(2, x.stats.plan / maxDay * 100) + '%"></span><span class="sp-day-actual" style="height:' + Math.max(2, x.stats.actual / maxDay * 100) + '%"></span></div><b>' + day + '</b><small>' + fmt(x.stats.actual) + '</small></div>';
    }).join("");
    var focus = lineStats.filter(function (x) { return x.plan > 0; }).sort(function (a, b) { return a.achievement - b.achievement; }).slice(0, 5).map(function (x) {
      var remark = x.rows.map(function (r) { return r.line_remarks; }).filter(Boolean)[0] || "Review output, bottleneck operation and line balance.";
      return '<div class="sp-focus-row"><b>LINE ' + escapeHtml(x.code) + '</b><strong>' + fmt(x.achievement, 1) + '%</strong><small>' + escapeHtml(remark) + '</small></div>';
    }).join("") || '<div class="sp-clear">No line with plan data to follow up.</div>';
    var tableRows = lineStats.map(function (x) {
      var color = x.achievement >= 100 ? "#279b7c" : x.achievement >= 90 ? "#d09a45" : "#cf727b";
      return '<tr><td><b>' + escapeHtml(x.code) + '</b></td><td>' + escapeHtml(x.chief) + '</td><td>' + fmt(x.plan) + '</td><td>' + fmt(x.actual) + '</td><td style="color:' + (x.variance >= 0 ? "#279b7c" : "#cf727b") + '">' + (x.variance > 0 ? "+" : "") + fmt(x.variance) + '</td><td style="color:' + color + '">' + fmt(x.achievement, 1) + '%</td><td>' + fmt(x.efficiency, 1) + '%</td><td>' + fmt(x.productivity, 2) + '</td></tr>';
    }).join("");
    var monthLabel = new Date(month + "-01T00:00:00").toLocaleDateString("en-GB", { month: "long", year: "numeric" }).toUpperCase();
    return '<div class="sp-heading"><div><div class="sp-eyebrow">DRESS II SEWING · PERFORMANCE CONTROL</div><h2>SEWING PERFORMANCE</h2><p>MTD SUMMARY · ' + monthLabel + ' · DATA THROUGH ' + latest + '</p></div><div class="sp-live-tag">● EXCEL DATA SYNCED</div></div>' +
      '<div class="sp-kpis">' +
      '<div class="sp-kpi"><small>ACTUAL MTD</small><b>' + fmt(mtd.actual) + '</b><em>PCS PRODUCED</em></div>' +
      '<div class="sp-kpi"><small>PLAN MTD</small><b>' + fmt(mtd.plan) + '</b><em>PCS TARGET</em></div>' +
      '<div class="sp-kpi"><small>ACHIEVEMENT</small><b>' + fmt(mtd.achievement, 1) + '%</b><em>ACTUAL / PLAN</em></div>' +
      '<div class="sp-kpi"><small>EFFICIENCY</small><b>' + fmt(mtd.efficiency, 1) + '%</b><em>ACTUAL EARNED MIN / AVAILABLE MIN</em></div>' +
      '<div class="sp-kpi"><small>PRODUCTIVITY</small><b>' + fmt(mtd.productivity, 2) + '</b><em>PCS / MP / HOUR</em></div>' +
      '</div>' +
      '<div class="sp-kpis sp-daily-kpis">' +
      '<div class="sp-kpi sp-kpi-daily"><small>LATEST DAY · ' + latest + '</small><b>' + fmt(daily.actual) + ' <i>/ ' + fmt(daily.plan) + '</i></b><em>ACTUAL / PLAN · ' + fmt(daily.achievement, 1) + '% ACHIEVEMENT</em></div>' +
      '<div class="sp-kpi sp-kpi-daily"><small>DAILY EFFICIENCY</small><b>' + fmt(daily.efficiency, 1) + '%</b><em>BASED ON ACTUAL WORKING HOURS & PLAN MP</em></div>' +
      '<div class="sp-kpi sp-kpi-daily"><small>PLAN EFFICIENCY</small><b>' + fmt(mtd.planEfficiency, 1) + '%</b><em>PLAN OUTPUT VS PLAN AVAILABLE MINUTES</em></div>' +
      '</div>' +
      '<div class="sp-visual-grid">' +
      '<section class="sp-panel"><div class="sp-panel-head"><div><h3>PLAN VS ACTUAL PER LINE</h3><p>MTD · PCS</p></div><div class="sp-legend"><span><i class="sp-legend-plan"></i>PLAN</span><span><i class="sp-legend-actual"></i>ACTUAL</span></div></div><div class="sp-bars">' + lineBars + '</div></section>' +
      '<section class="sp-panel"><div class="sp-panel-head"><div><h3>PLAN VS ACTUAL PER CHIEF</h3><p>MTD · PCS</p></div></div><div class="sp-chief-bars">' + chiefBars + '</div><div class="sp-panel-note">Chief performance is aggregated from the line-to-chief mapping in SETUP.</div></section>' +
      '<section class="sp-panel"><div class="sp-panel-head"><div><h3>DAILY OUTPUT TREND</h3><p>LAST 12 REPORTED WORKING DAYS · PCS</p></div></div><div class="sp-day-chart">' + dailyBars + '</div><div class="sp-legend sp-day-legend"><span><i class="sp-legend-plan"></i>PLAN</span><span><i class="sp-legend-actual"></i>ACTUAL</span></div></section>' +
      '<section class="sp-panel"><div class="sp-panel-head"><div><h3>PRIORITY FOLLOW-UP</h3><p>LOWEST ACHIEVEMENT · MTD</p></div></div><div class="sp-focus-list">' + focus + '</div></section>' +
      '</div>' +
      '<section class="sp-panel sp-table-panel"><div class="sp-panel-head"><div><h3>LINE PERFORMANCE DETAIL</h3><p>PLAN, ACTUAL, VARIANCE, ACHIEVEMENT, EFFICIENCY & PRODUCTIVITY</p></div><span class="sp-live-tag">17-LINE FORMAT</span></div><div class="sp-table-wrap"><table class="sp-table"><thead><tr><th>LINE</th><th>CHIEF</th><th>PLAN MTD</th><th>ACTUAL MTD</th><th>VARIANCE</th><th>ACH %</th><th>EFF %</th><th>PCS / MP / H</th></tr></thead><tbody>' + tableRows + '</tbody></table></div></section>';
  }

  function renderTVSection() {
    var section = document.getElementById("tv-sewing-view");
    if (!section) return;
    section.innerHTML = tvSectionHtml();
  }

  function showTV(view) {
    activeView = view === "sewing" ? "sewing" : "production";
    var productionSelectors = [".pulse-panel", ".kpis", ".section-head", ".lines", ".variance-panel", ".lower"];
    productionSelectors.forEach(function (sel) {
      document.querySelectorAll(sel).forEach(function (el) { el.classList.toggle("hidden", activeView === "sewing"); });
    });
    var section = document.getElementById("tv-sewing-view");
    if (section) section.classList.toggle("hidden", activeView !== "sewing");
    document.querySelectorAll(".tv-nav-btn").forEach(function (btn) {
      var selected = btn.getAttribute("data-tv-view") === activeView;
      btn.classList.toggle("active", selected);
    });
    if (activeView === "sewing") renderTVSection();
  }

  function mountTV() {
    var shell = document.querySelector(".tv .shell");
    if (!shell) return;
    var top = shell.querySelector(".top");
    if (top && !document.getElementById("tv-view-nav")) {
      var nav = document.createElement("nav");
      nav.id = "tv-view-nav";
      nav.className = "tv-view-nav";
      nav.innerHTML = '<button class="tv-nav-btn active" data-tv-view="production">LIVE PRODUCTION</button><button class="tv-nav-btn" data-tv-view="sewing">SEWING PERFORMANCE</button>';
      top.insertAdjacentElement("afterend", nav);
      nav.querySelectorAll("button").forEach(function (btn) { btn.onclick = function () { showTV(btn.getAttribute("data-tv-view")); }; });
    }
    var footer = shell.querySelector(".foot");
    if (!document.getElementById("tv-sewing-view")) {
      var section = document.createElement("section");
      section.id = "tv-sewing-view";
      section.className = "sp-tv-view hidden";
      if (footer) footer.insertAdjacentElement("beforebegin", section); else shell.appendChild(section);
    }
    showTV(activeView);
  }

  function renderInput() {
    if (!["admin", "ie"].includes(role) || !session) { loginView(); return; }
    document.body.className = "";
    app.innerHTML = '<main class="input-shell"><header class="top"><div class="brand"><div class="mark"></div><div><div class="eyebrow">BUSANA APPAREL GROUP</div><h1>DRESS 2</h1><div class="sub">SEWING PERFORMANCE DATA INPUT</div></div></div><div style="text-align:right"><div class="live">SIGNED IN · ' + escapeHtml(role.toUpperCase()) + '</div><button class="btn secondary" id="spLogout" style="margin-top:8px">Sign out</button></div></header>' +
      '<div class="toolbar"><div class="left"><button class="btn secondary" id="spBack">LIVE PRODUCTION INPUT</button><span class="tag">EXISTING DRESS 2 LOGIN · IE / ADMIN</span></div></div>' +
      '<section class="sp-upload-card"><div class="sp-eyebrow">MONTHLY WORKBOOK IMPORT</div><h2>Upload Sewing Performance Excel</h2><p>Upload the existing workbook without renaming its sheets. The TV dashboard will refresh from the imported data.</p>' +
      '<div class="sp-upload-drop"><label for="spWorkbook">SELECT EXCEL WORKBOOK (.xlsx)</label><input id="spWorkbook" type="file" accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"><small id="spFileName">No file selected</small></div>' +
      '<div class="sp-import-rules"><b>Required sheets</b><span>INPUT_ACTUAL · INPUT_PLAN · INPUT_JAM · PLAN_MP · PLAN_JAM · SETUP</span><p>Loading and Stock sheets are ignored. Blank actual cells mean not reported; blank cells do not erase previously imported values.</p></div>' +
      '<div class="sp-upload-actions"><span class="status" id="spImportStatus">Choose the latest monthly workbook to begin.</span><button class="btn" id="spImportBtn" disabled>VALIDATE & IMPORT EXCEL</button></div></section>' +
      '<section class="sp-upload-card sp-upload-history"><div class="sp-panel-head"><div><h3>DATA STATUS</h3><p>Current Sewing Performance records stored separately from Live Production.</p></div></div><div class="sp-status-grid"><div><small>RECORDS</small><b>' + fmt(rows.length) + '</b></div><div><small>LAST IMPORTED DATE</small><b>' + escapeHtml(rows.reduce(function (m, r) { return r.production_date > m ? r.production_date : m; }, "—")) + '</b></div><div><small>ACCESS</small><b>IE / ADMIN</b></div></div></section></main>';
    document.getElementById("spBack").onclick = function () { inputView(); };
    document.getElementById("spLogout").onclick = async function () { await db.auth.signOut(); session = null; role = null; loginView(); };
    var fileInput = document.getElementById("spWorkbook");
    var importBtn = document.getElementById("spImportBtn");
    var status = document.getElementById("spImportStatus");
    fileInput.onchange = function () {
      var file = fileInput.files && fileInput.files[0];
      importBtn.disabled = !file;
      document.getElementById("spFileName").textContent = file ? file.name + " · " + fmt(file.size / 1024, 1) + " KB" : "No file selected";
    };
    importBtn.onclick = function () {
      var file = fileInput.files && fileInput.files[0];
      if (file) importWorkbook(file, status, importBtn);
    };
    load().then(function () {
      var statusGrid = document.querySelector(".sp-status-grid");
      if (statusGrid) statusGrid.innerHTML = '<div><small>RECORDS</small><b>' + fmt(rows.length) + '</b></div><div><small>LAST IMPORTED DATE</small><b>' + escapeHtml(rows.reduce(function (m, r) { return r.production_date > m ? r.production_date : m; }, "—")) + '</b></div><div><small>ACCESS</small><b>IE / ADMIN</b></div>';
    });
  }

  window.sewingPerformance = {
    load: load,
    signature: signature,
    mountTV: mountTV,
    refreshTV: renderTVSection,
    renderInput: renderInput,
    showTV: showTV,
    getLastError: function () { return lastError; }
  };
})();