/* M365 Support Toolkit — tool page (tool.html?id=ScriptName)
   File: assets/tool.js   Version: 1.2.0-preview
   Tabs, actions (download / copy / share / select), "Last updated", and the simulation. */
(function () {
  "use strict";
  var K = window.M365TK;
  if (!K) return;
  var DATA = K.DATA, CFG = DATA.config || {};
  var t = K.t, esc = K.esc, pick = K.pick, icon = K.icon, toast = K.toast;

  var TABS = ["overview", "collects", "sim", "run", "outputs", "req", "gui"];
  var TAB_KEYS = { overview: "tab_overview", collects: "tab_collects", sim: "tab_sim", run: "tab_run", outputs: "tab_outputs", req: "tab_req", gui: "tab_gui" };
  var ui = { tab: null, runFormat: "ps1" };
  var sim = { idx: 0, phase: 0, playing: false, timer: null, started: false };
  var reduceMotion = window.matchMedia && matchMedia("(prefers-reduced-motion: reduce)").matches;

  function $(s, r) { return (r || document).querySelector(s); }
  // Escape text and keep file extensions (.ps1 / .txt) left-to-right inside Arabic text
  function escF(str) { return esc(str).replace(/\u200E?\.(ps1|txt)\b/g, '<span class="ltr">.$1</span>'); }
  function arr(key) {   // list texts from i18n (arrays)
    var I = window.M365TK_I18N || {}, l = K.lang();
    var v = (I[l] && I[l][key]) || (I.en && I.en[key]) || [];
    return Array.isArray(v) ? v : [v];
  }
  function pickList(obj) { if (!obj) return []; var v = obj[K.lang()] || obj.en || []; return Array.isArray(v) ? v : [v]; }
  function locale() { return K.lang() === "en" ? "en-GB" : "ar-EG"; }

  /* ---------- URLs, file names, run line ---------- */
  function toolId() { return new URLSearchParams(location.search).get("id") || ""; }
  function pageUrl(s) { return (CFG.siteUrl || "") + "tool.html?id=" + encodeURIComponent(s.id) + "&lang=" + K.lang(); }
  function fileUrl(s) { return (CFG.scriptsBase || "") + s.file; }
  function githubUrl(s) { return "https://github.com/" + CFG.repo + "/blob/" + (CFG.branch || "main") + "/" + (s.repoPath || s.file); }
  function txtName(s) { return s.file.replace(/\.ps1$/i, ".txt"); }
  function runLine(s, fmt) {
    var name = fmt === "txt" ? txtName(s) : s.file;
    return '& ([scriptblock]::Create((Get-Content -Raw -Encoding UTF8 "$HOME\\Downloads\\' + name + '")))';
  }
  function isReady(s) { return s.status === "ready"; }

  /* ---------- Clipboard ---------- */
  function copyText(text) {
    if (navigator.clipboard && window.isSecureContext) return navigator.clipboard.writeText(text);
    return new Promise(function (res, rej) {
      var ta = document.createElement("textarea");
      ta.value = text; ta.setAttribute("readonly", ""); ta.style.position = "absolute"; ta.style.left = "-9999px";
      document.body.appendChild(ta); ta.select();
      try { document.execCommand("copy") ? res() : rej(); } catch (e) { rej(e); }
      document.body.removeChild(ta);
    });
  }

  /* ---------- Load the script file (for download / copy) ---------- */
  var fileCache = {};
  function loadScript(s) {
    if (fileCache[s.file]) return Promise.resolve(fileCache[s.file]);
    return fetch(fileUrl(s), { cache: "no-cache" }).then(function (r) {
      if (!r.ok) throw new Error("HTTP " + r.status);
      return r.text();
    }).then(function (txt) {
      txt = txt.replace(/^\uFEFF/, "");
      fileCache[s.file] = txt;
      return txt;
    });
  }
  function saveFile(name, text) {
    // UTF-8 with BOM so Arabic text shows correctly in Windows PowerShell 5.1
    var blob = new Blob(["\uFEFF" + text], { type: "text/plain;charset=utf-8" });
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }
  function showFail(s) {
    var box = $("#act-error");
    if (!box) return;
    box.innerHTML = icon("alert") + "<div><p>" + esc(t("dl_failed")) + '</p><a href="' + esc(githubUrl(s)) + '" target="_blank" rel="noopener">' + esc(t("open_github")) + "</a></div>";
    box.hidden = false;
  }

  /* ---------- "Last updated" from GitHub (cached 12 hours, falls back to the date in the data) ---------- */
  function fmtDate(iso) {
    try { return new Intl.DateTimeFormat(locale(), { day: "numeric", month: "short", year: "numeric" }).format(new Date(iso)); }
    catch (e) { return String(iso).slice(0, 10); }
  }
  function loadUpdated(s) {
    var el = $("#meta-updated");
    if (!el) return;
    if (!isReady(s)) { el.textContent = "—"; return; }
    if (s.updated) el.textContent = fmtDate(s.updated);
    var key = "m365tk-upd-" + s.file, cached = null;
    try { cached = JSON.parse(K.store(key) || "null"); } catch (e) { cached = null; }
    if (cached && Date.now() - cached.at < 12 * 3600 * 1000) { el.textContent = fmtDate(cached.date); return; }
    if (!CFG.repo || location.protocol === "file:") { if (!s.updated) el.textContent = "—"; return; }
    var api = "https://api.github.com/repos/" + CFG.repo + "/commits?per_page=1&path=" + encodeURIComponent(s.repoPath || s.file);
    fetch(api).then(function (r) { if (!r.ok) throw 0; return r.json(); }).then(function (j) {
      var d = j && j[0] && j[0].commit && j[0].commit.committer && j[0].commit.committer.date;
      if (!d) throw 0;
      K.store(key, JSON.stringify({ at: Date.now(), date: d }));
      var e2 = $("#meta-updated"); if (e2) e2.textContent = fmtDate(d);
    }).catch(function () { var e2 = $("#meta-updated"); if (e2 && !s.updated) e2.textContent = "—"; });
  }

  /* ---------- Selection (used later by the Downloads page) ---------- */
  function getSel() { try { return JSON.parse(K.store("m365tk-selection") || "[]"); } catch (e) { return []; } }
  function setSel(a) { K.store("m365tk-selection", JSON.stringify(a)); }

  /* ---------- Panels ---------- */
  function listHtml(items, ordered, cls) {
    var tag = ordered ? "ol" : "ul";
    return "<" + tag + ' class="' + (cls || "list") + '">' + items.map(function (x) { return "<li>" + escF(x) + "</li>"; }).join("") + "</" + tag + ">";
  }

  // "Works on": one / several / file / group / DL / all
  var TARGET_ICONS = { one: "user", many: "users", file: "file", group: "users", dl: "mail", all: "globe" };
  function targetsHtml(s) {
    var tg = s.targets || [];
    if (!tg.length) return "";
    var chips = tg.map(function (k) { return '<li class="target">' + icon(TARGET_ICONS[k] || "check") + "<span>" + esc(t("tg_" + k)) + "</span></li>"; }).join("");
    var notes = "";
    if (tg.indexOf("file") > -1) notes += "<li>" + esc(t("tg_file_note")) + "</li>";
    if (tg.length > 1) notes += "<li>" + esc(t("tg_many_note")) + "</li>";
    return '<section class="targets-box"><h3>' + esc(t("tg_title")) + '</h3><p class="muted small">' + esc(t("tg_intro")) + "</p>" +
      '<ul class="targets">' + chips + "</ul>" + (notes ? '<ul class="list targets-notes">' + notes + "</ul>" : "") + "</section>";
  }

  function panelOverview(s) {
    return '<div class="stack">' +
      "<section><h3>" + esc(t("ov_what")) + "</h3><p class=\"lead\">" + esc(pick(s.what)) + "</p></section>" +
      targetsHtml(s) +
      "<section><h3>" + esc(t("ov_when")) + "</h3>" + listHtml(pickList(s.when), false, "list list-check") + "</section>" +
      "<section><h3>" + esc(t("ov_asks")) + "</h3>" + listHtml(pickList(s.asks), true, "list list-num") + "</section>" +
      '<section class="note note-ok">' + icon("eye") + "<div><h3>" + esc(t("ov_notes")) + "</h3>" + listHtml(pickList(s.notes)) + "</div></section>" +
      "</div>";
  }

  function panelCollects(s) {
    var rows = (s.collects || []).map(function (c) {
      var needs = c.needs ? '<span class="chip chip-need ltr">' + esc(c.needs) + "</span>" : "";
      if (c.needsNote) needs += '<span class="need-note">' + esc(pick(c.needsNote)) + "</span>";
      if (!needs) needs = '<span class="muted">' + esc(t("needs_none")) + "</span>";
      return "<tr>" +
        '<th scope="row">' + esc(pick(c.part)) + "</th>" +
        '<td data-label="' + esc(t("col_items")) + '">' + esc(pick(c.items)) + "</td>" +
        '<td data-label="' + esc(t("col_needs")) + '">' + needs + "</td>" +
        '<td data-label="' + esc(t("col_mode")) + '"><span class="chip ' + (c.mode === "q" ? "chip-q" : "chip-f") + '">' + esc(t(c.mode === "q" ? "mode_q" : "mode_f")) + "</span></td>" +
        "</tr>";
    }).join("");
    return '<div class="stack">' +
      '<p class="note note-ok">' + icon("eye") + "<span>" + esc(t("col_intro")) + "</span></p>" +
      '<div class="table-wrap"><table class="data-table"><thead><tr>' +
        '<th scope="col">' + esc(t("col_part")) + '</th><th scope="col">' + esc(t("col_items")) + '</th><th scope="col">' + esc(t("col_needs")) + '</th><th scope="col">' + esc(t("col_mode")) + '</th>' +
      "</tr></thead><tbody>" + rows + "</tbody></table></div>" +
      "<section><h3>" + esc(t("col_not")) + "</h3>" + listHtml(pickList(s.notCollected), false, "list list-x") + "</section>" +
      "</div>";
  }

  function panelSim() {
    return '<div class="stack">' +
      '<p class="muted">' + esc(t("sim_intro")) + "</p>" +
      '<div class="term" dir="ltr">' +
        '<div class="term-bar"><span class="dots" aria-hidden="true"><i></i><i></i><i></i></span><span>Windows PowerShell</span></div>' +
        '<pre class="term-body" id="term-body" tabindex="0" aria-label="PowerShell simulation"></pre>' +
      "</div>" +
      '<div class="sim-controls">' +
        '<button type="button" class="btn btn-primary" id="sim-toggle"></button>' +
        '<button type="button" class="btn" id="sim-skip">' + esc(t("sim_skip")) + "</button>" +
        '<button type="button" class="btn" id="sim-restart">' + icon("undo") + esc(t("sim_restart")) + "</button>" +
      "</div>" +
      '<div id="sim-after" hidden></div>' +
      "</div>";
  }

  function panelRun(s) {
    var methods = [
      { n: 1, title: "run_m1_t", steps: "run_m1_s" },
      { n: 2, title: "run_m2_t", steps: "run_m2_s", note: "run_m2_note" },
      { n: 3, title: "run_m3_t", steps: "run_m3_s", line: true }
    ];
    return '<div class="stack">' +
      '<p class="muted">' + esc(t("run_intro")) + "</p>" +
      methods.map(function (m) {
        var extra = "";
        if (m.note) extra += '<p class="note note-info">' + icon("alert") + "<span>" + esc(t(m.note)) + "</span></p>";
        if (m.line) {
          extra += '<div class="fmt" role="radiogroup" aria-label="' + esc(t("run_format")) + '">' +
            '<span class="fmt-label">' + esc(t("run_format")) + "</span>" +
            ["ps1", "txt"].map(function (f) {
              return '<label class="fmt-opt"><input type="radio" name="runfmt" value="' + f + '"' + (ui.runFormat === f ? " checked" : "") + '><span class="ltr">.' + f + "</span></label>";
            }).join("") + "</div>" +
            '<div class="code"><code id="run-line">' + esc(runLine(s, ui.runFormat)) + '</code><button type="button" class="btn btn-sm" id="copy-line-inline"' + (isReady(s) ? "" : ' disabled aria-disabled="true"') + '>' + esc(t("btn_copy_run")) + "</button></div>" +
            '<p class="muted small">' + esc(t("run_path_note")) + "</p>";
        }
        return '<section class="method"><div class="method-head"><span class="step-num" aria-hidden="true">' + m.n + "</span><h3>" + escF(t(m.title)) + "</h3></div>" +
          listHtml(arr(m.steps), true, "list list-num") + extra + "</section>";
      }).join("") +
      "</div>";
  }

  var OUT_FILES = { docx: ["Report.docx", "out_docx", "file"], xlsx: ["Report.xlsx", "out_xlsx", "file"], json: ["Report.json", "out_json", "file"],
                    html: ["Report.html", "out_html", "globe"], log: ["Activity log.json", "out_log", "lock"], fp: ["Activity log fingerprint.txt", "out_fp", "check"] };
  function panelOutputs(s) {
    return '<div class="stack">' +
      "<p>" + esc(t("out_intro")) + "</p>" +
      '<div class="code code-plain"><code>Desktop\\M365 Toolkit Reports\\' + esc(s.id) + " &lt;yyyy-MM-dd HHmm&gt;\\</code></div>" +
      '<ul class="files">' + (s.outputs || []).map(function (k) {
        var f = OUT_FILES[k]; if (!f) return "";
        return '<li><span class="file-icon">' + icon(f[2]) + '</span><div><strong class="ltr">' + esc(f[0]) + "</strong><p>" + esc(t(f[1])) + "</p></div></li>";
      }).join("") + "</ul></div>";
  }

  function panelReq(s) {
    var licRows = (s.licenses || []).map(function (lic) {
      var parts = (s.collects || []).filter(function (c) {
        return c.needs === lic || (c.needsNote && (c.needsNote.en || "").indexOf(lic) > -1);
      }).map(function (c) { return pick(c.part); });
      return '<li><span class="chip chip-need ltr">' + esc(lic) + "</span><span>" + esc(parts.join("، ").replace(/، /g, K.lang() === "en" ? ", " : "، ")) + "</span></li>";
    }).join("");
    return '<div class="stack">' +
      "<section><h3>" + esc(t("req_perm")) + "</h3>" + listHtml(pickList(s.permissions)) + "</section>" +
      "<section><h3>" + esc(t("req_lic")) + '</h3><ul class="lic-list">' + licRows + "</ul>" +
        '<p class="note note-info">' + icon("alert") + "<span>" + esc(t("req_lic_note")) + "</span></p></section>" +
      "<section><h3>" + esc(t("req_soft")) + "</h3>" + listHtml(arr("req_soft_items")) + "</section>" +
      "</div>";
  }

  /* ---------- Actions (side panel) ---------- */
  function actionsHtml(s) {
    var ready = isReady(s), dis = ready ? "" : ' disabled aria-disabled="true"';
    var selected = getSel().indexOf(s.id) > -1;
    return '<div class="act-card">' +
      "<h2>" + esc(t("act_title")) + "</h2>" +
      (ready ? "" : '<p class="note note-warn small">' + icon("alert") + "<span>" + esc(t("not_ready_action")) + "</span></p>") +
      '<button type="button" class="btn btn-primary btn-block" data-act="dl-ps1"' + dis + ">" + icon("download") + escF(t("btn_dl_ps1")) + "</button>" +
      '<button type="button" class="btn btn-block" data-act="dl-txt"' + dis + ">" + icon("download") + escF(t("btn_dl_txt")) + "</button>" +
      '<p class="muted small">' + escF(t("txt_hint")) + "</p>" +
      '<div class="act-sep"></div>' +
      '<button type="button" class="btn btn-block" data-act="copy-script"' + dis + ">" + icon("file") + esc(t("btn_copy_script")) + "</button>" +
      '<button type="button" class="btn btn-block" data-act="copy-run"' + dis + ">" + icon("terminal") + esc(t("btn_copy_run")) + "</button>" +
      '<button type="button" class="btn btn-block" data-act="copy-steps"' + dis + ">" + icon("clipboard") + esc(t("btn_copy_steps")) + "</button>" +
      '<button type="button" class="btn btn-block" data-act="share">' + icon("send") + esc(t("btn_share")) + "</button>" +
      '<button type="button" class="btn btn-block btn-select' + (selected ? " is-on" : "") + '" data-act="select" aria-pressed="' + selected + '"' + dis + ">" +
        icon(selected ? "check" : "download") + esc(t(selected ? "btn_selected" : "btn_select")) + "</button>" +
      '<div class="act-error" id="act-error" role="alert" hidden></div>' +
      "</div>";
  }

  function stepsText(s) {
    var line = runLine(s, "ps1");
    return [
      t("sc_title", { name: pick(s.name) }), "",
      "1. " + t("sc1", { url: pageUrl(s) }),
      "2. " + t("sc2"),
      "3. " + t("sc3"), "   " + line,
      "4. " + t("sc4"),
      "5. " + t("sc5"),
      "6. " + t("sc6")
    ].join("\n").replace(/\u00A0/g, " ");
  }

  function onAction(s, act, btn) {
    if (btn.disabled) return;
    var err = $("#act-error"); if (err) err.hidden = true;
    if (act === "dl-ps1" || act === "dl-txt") {
      loadScript(s).then(function (txt) { saveFile(act === "dl-txt" ? txtName(s) : s.file, txt); toast(t("dl_started")); })
        .catch(function () { showFail(s); });
    } else if (act === "copy-script") {
      loadScript(s).then(function (txt) { return copyText(txt); }).then(function () { toast(t("copied")); })
        .catch(function () { showFail(s); });
    } else if (act === "copy-run") {
      copyText(runLine(s, ui.runFormat)).then(function () { toast(t("copied")); });
    } else if (act === "copy-steps") {
      copyText(stepsText(s)).then(function () { toast(t("copied")); });
    } else if (act === "share") {
      copyText(pageUrl(s)).then(function () { toast(t("link_copied")); });
    } else if (act === "select") {
      var sel = getSel(), i = sel.indexOf(s.id);
      if (i > -1) { sel.splice(i, 1); toast(t("removed_sel")); } else { sel.push(s.id); toast(t("added_sel")); }
      setSel(sel);
      var on = i === -1;
      btn.classList.toggle("is-on", on); btn.setAttribute("aria-pressed", String(on));
      btn.innerHTML = icon(on ? "check" : "download") + esc(t(on ? "btn_selected" : "btn_select"));
    }
  }

  /* ---------- Simulation ---------- */
  var DELAY = { cmd: 900, blank: 120, head: 300, dim: 380, step: 520, ok: 300, warn: 420, high: 480, skip: 380, ask: 700, result: 600 };
  function lineHtml(l, withAnswer) {
    var type = l[0], text = esc(l[1]);
    if (type === "ask") return '<span class="t-ask">' + text + "</span>" + (withAnswer ? '<span class="t-ans">' + esc(l[2] || "") + "</span>" : '<span class="t-cursor">▍</span>');
    if (type === "cmd") return '<span class="t-cmd">' + text + "</span>";
    return '<span class="t-' + type + '">' + text + "</span>";
  }
  function simDraw(s) {
    var body = $("#term-body");
    if (!body) return;
    var lines = s.sim || [], out = [];
    for (var i = 0; i < sim.idx && i < lines.length; i++) out.push(lineHtml(lines[i], true));
    if (sim.idx < lines.length && sim.phase === 1) out.push(lineHtml(lines[sim.idx], false));
    body.innerHTML = out.join("\n");
    body.scrollTop = body.scrollHeight;
    var done = sim.idx >= lines.length;
    var tg = $("#sim-toggle");
    if (tg) {
      tg.innerHTML = done ? icon("undo") + esc(t("sim_restart")) : (sim.playing ? esc(t("sim_pause")) : icon("play") + esc(t("sim_play")));
      tg.setAttribute("data-mode", done ? "restart" : (sim.playing ? "pause" : "play"));
    }
    var sk = $("#sim-skip"); if (sk) sk.hidden = done;
    var rs = $("#sim-restart"); if (rs) rs.hidden = done;   // the main button already says "Restart" at the end
    var after = $("#sim-after");
    if (after) { after.hidden = !done; if (done) after.innerHTML = simAfter(s); }
  }
  function simAfter(s) {
    var files = (s.outputs || []).map(function (k) { var f = OUT_FILES[k]; return f ? '<li><span class="file-icon">' + icon(f[2]) + '</span><strong class="ltr">' + esc(f[0]) + "</strong></li>" : ""; }).join("");
    var sev = { high: ["sev-high", "sev_high", "alert"], warn: ["sev-warn", "sev_warn", "alert"], ok: ["sev-ok", "sev_ok", "check"], info: ["sev-info", "sev_info", "eye"] };
    var cards = (s.sample || []).map(function (x) {
      var v = sev[x.sev] || sev.info;
      return '<li class="finding ' + v[0] + '"><span class="sev">' + icon(v[2]) + esc(t(v[1])) + "</span><p><strong>" + esc(pick(x.text)) + "</strong></p>" +
        '<p class="muted"><span class="next-label">' + esc(t("next_label")) + ":</span> " + esc(pick(x.next)) + "</p></li>";
    }).join("");
    return '<div class="sim-after-grid">' +
      '<section><h3>' + esc(t("sim_files")) + '</h3><ul class="files files-compact">' + files + "</ul></section>" +
      '<section><h3>' + esc(t("sim_sample")) + ' <span class="chip">' + esc(t("sim_note")) + '</span></h3><ul class="findings">' + cards + "</ul></section>" +
      "</div>";
  }
  function simStep(s) {
    clearTimeout(sim.timer);
    if (!sim.playing) return;
    var lines = s.sim || [];
    if (sim.idx >= lines.length) { sim.playing = false; simDraw(s); return; }
    var l = lines[sim.idx];
    if (l[0] === "ask" && sim.phase === 0) {         // show the question, wait, then "type" the answer
      sim.phase = 1; simDraw(s);
      sim.timer = setTimeout(function () { simStep(s); }, 1100);
      return;
    }
    sim.phase = 0; sim.idx++;
    simDraw(s);
    sim.timer = setTimeout(function () { simStep(s); }, DELAY[l[0]] || 300);
  }
  function simPlay(s) { sim.started = true; sim.playing = true; simStep(s); }
  function simPause(s) { sim.playing = false; clearTimeout(sim.timer); simDraw(s); }
  function simAll(s) { clearTimeout(sim.timer); sim.playing = false; sim.phase = 0; sim.idx = (s.sim || []).length; simDraw(s); }
  function simRestart(s) { clearTimeout(sim.timer); sim.idx = 0; sim.phase = 0; simPlay(s); }
  function bindSim(s) {
    var tg = $("#sim-toggle");
    if (!tg) return;
    tg.addEventListener("click", function () {
      var m = tg.getAttribute("data-mode");
      if (m === "restart") simRestart(s); else if (m === "pause") simPause(s); else simPlay(s);
    });
    $("#sim-skip").addEventListener("click", function () { simAll(s); });
    $("#sim-restart").addEventListener("click", function () { simRestart(s); });
    simDraw(s);
  }
  function onSimTabShown(s) {
    if (sim.started) { if (sim.playing) simStep(s); return; }
    if (reduceMotion) { sim.started = true; simAll(s); return; }
    simPlay(s);
  }

  /* ---------- Tabs ---------- */
  function initialTab() {
    var h = (location.hash || "").replace("#", "");
    return TABS.indexOf(h) > -1 ? h : "overview";
  }
  function showTab(s, name, focus) {
    ui.tab = name;
    TABS.forEach(function (n) {
      var b = $("#tab-" + n), p = $("#panel-" + n);
      var on = n === name;
      if (b) { b.setAttribute("aria-selected", String(on)); b.tabIndex = on ? 0 : -1; if (on && focus) b.focus(); }
      if (p) p.hidden = !on;
    });
    try { history.replaceState(null, "", location.pathname + location.search + "#" + name); } catch (e) {}
    if (name === "sim") onSimTabShown(s);
    else if (sim.playing) { clearTimeout(sim.timer); }   // pause timer quietly while hidden; resumes when shown
  }

  /* ---------- Page ---------- */
  function renderNotFound() {
    var root = $("#tool-root");
    document.title = t("notfound_t") + " · " + t("site_name");
    root.innerHTML = '<div class="container empty-state">' + icon("alert") + "<h1>" + esc(t("notfound_t")) + "</h1><p>" + esc(t("notfound_d")) + '</p><a class="btn btn-primary" href="index.html">' + esc(t("crumb_home")) + "</a></div>";
  }

  function render() {
    var root = $("#tool-root");
    if (!root) return;
    var s = K.scriptById(toolId());
    if (!s) { renderNotFound(); return; }
    if (!ui.tab) ui.tab = initialTab();
    document.title = pick(s.name) + " · " + t("site_name");

    var badge = s.type === "fix"
      ? '<span class="badge badge-fix">' + icon("wrench") + esc(t("badge_fix")) + "</span>"
      : '<span class="badge badge-read">' + icon("eye") + esc(t("badge_read")) + "</span>";
    var version = s.version ? '<span class="ltr">v' + esc(s.version) + "</span>" : esc(t("version_planned"));

    var panels = { overview: panelOverview(s), collects: panelCollects(s), sim: panelSim(), run: panelRun(s), outputs: panelOutputs(s), req: panelReq(s), gui: panelGui(s) };

    root.innerHTML =
      '<div class="container">' +
        '<nav class="crumbs" aria-label="Breadcrumb"><a href="index.html">' + esc(t("crumb_home")) + "</a>" + icon("arrow", "flip") +
          '<a href="' + esc(K.catHref(s.category)) + '">' + esc(K.catName(s.category)) + "</a>" + icon("arrow", "flip") +
          '<span aria-current="page">' + esc(pick(s.name)) + "</span></nav>" +

        '<header class="tool-head">' +
          '<span class="tool-icon">' + (K.cardIcon?K.cardIcon("file"):icon("file")) + "</span>" +
          '<div class="tool-head-text">' +
            '<div class="tool-title-row"><h1>' + esc(pick(s.name)) + "</h1>" + badge + "</div>" +
            '<p class="tool-meta"><span class="ltr mono">' + esc(s.file) + "</span><span>" + esc(t("version_label")) + ": " + version + "</span>" +
              "<span>" + esc(t("last_updated")) + ': <span id="meta-updated">—</span></span></p>' +
            '<p class="tool-summary">' + esc(pick(s.summary)) + "</p>" +
          "</div>" +
        "</header>" +

        (isReady(s) ? "" : '<div class="banner banner-planned" role="note">' + icon("alert") + "<div><strong>" + esc(t("planned_title")) + "</strong><p>" + esc(t("planned_desc")) + "</p></div></div>") +

        '<div class="tool-layout">' +
          '<aside class="tool-aside" aria-label="' + esc(t("act_title")) + '">' + actionsHtml(s) + "</aside>" +
          '<div class="tool-main">' +
            '<div class="tabs" role="tablist" aria-label="' + esc(pick(s.name)) + '">' +
              TABS.map(function (n) {
                return '<button type="button" role="tab" class="tab" id="tab-' + n + '" aria-controls="panel-' + n + '" aria-selected="false" tabindex="-1">' +
                  (n === "sim" ? icon("play") : "") + esc(t(TAB_KEYS[n])) + "</button>";
              }).join("") +
            "</div>" +
            TABS.map(function (n) {
              return '<div class="panel" role="tabpanel" id="panel-' + n + '" aria-labelledby="tab-' + n + '" tabindex="0" hidden>' + panels[n] + "</div>";
            }).join("") +
          "</div>" +
        "</div>" +
      "</div>";

    // Tabs: click + arrow keys
    var tabs = TABS.map(function (n) { return $("#tab-" + n); });
    tabs.forEach(function (b, i) {
      b.addEventListener("click", function () { showTab(s, TABS[i]); });
      b.addEventListener("keydown", function (e) {
        var rtl = document.documentElement.dir === "rtl", next = null;
        if (e.key === (rtl ? "ArrowLeft" : "ArrowRight")) next = (i + 1) % TABS.length;
        else if (e.key === (rtl ? "ArrowRight" : "ArrowLeft")) next = (i - 1 + TABS.length) % TABS.length;
        else if (e.key === "Home") next = 0; else if (e.key === "End") next = TABS.length - 1;
        if (next !== null) { e.preventDefault(); showTab(s, TABS[next], true); }
      });
    });

    // Actions
    root.querySelectorAll("[data-act]").forEach(function (b) {
      b.addEventListener("click", function () { onAction(s, b.getAttribute("data-act"), b); });
    });

    // Run line format + inline copy
    root.querySelectorAll('input[name="runfmt"]').forEach(function (r) {
      r.addEventListener("change", function () { ui.runFormat = r.value; var c = $("#run-line"); if (c) c.textContent = runLine(s, ui.runFormat); });
    });
    var il = $("#copy-line-inline");
    if (il) il.addEventListener("click", function () { copyText(runLine(s, ui.runFormat)).then(function () { toast(t("copied")); }); });

    bindSim(s);
    showTab(s, ui.tab);
    loadUpdated(s);
  }

  K.renderPage = render;
})();
