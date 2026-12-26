/* M365 Support Toolkit — Downloads page (downloads.html)
   File: assets/downloads.js   Version: 1.3.0-preview
   Two choices: "All ready tools" or "My selection" (shared with tools.html and tool.html), as .ps1 or .txt.
   The ZIP itself is built in assets/zip.js. */
(function () {
  "use strict";
  var K = window.M365TK, Z = window.M365ZIP;
  if (!K || !Z) return;
  var DATA = K.DATA;
  var t = K.t, esc = K.esc, pick = K.pick, icon = K.icon, toast = K.toast;

  function $(s, r) { return (r || document).querySelector(s); }
  function isReady(s) { return s && s.status === "ready"; }
  function getSel() {
    var a; try { a = JSON.parse(K.store("m365tk-selection") || "[]"); } catch (e) { a = []; }
    return a.filter(function (id) { return isReady(K.scriptById(id)); });
  }
  function setSel(a) { K.store("m365tk-selection", JSON.stringify(a)); }
  function getFormat() { return K.store("m365tk-format") === "txt" ? "txt" : "ps1"; }

  /* ---------- Pieces ---------- */
  function formatHtml() {
    var f = getFormat();
    return '<div class="dl-format">' +
      '<span class="flabel" id="fmt-label">' + esc(t("dl_fmt")) + "</span>" +
      '<div class="dl-fmt-opts" role="radiogroup" aria-labelledby="fmt-label">' +
        ["ps1", "txt"].map(function (x) {
          return '<button type="button" role="radio" class="dl-fmt" data-fmt="' + x + '" aria-checked="' + (f === x) + '">' +
            '<strong><bdi dir="ltr">.' + x + "</bdi></strong><span>" + esc(t("dl_fmt_" + x)) + "</span></button>";
        }).join("") +
      "</div></div>";
  }

  function allCard() {
    var n = Z.readyTools().length;
    return '<section class="dl-card" aria-labelledby="dl-all-t">' +
      '<div class="dl-card-head"><span class="card-icon">' + icon("download") + "</span><div>" +
        '<h2 id="dl-all-t">' + esc(t("dl_all_t")) + "</h2>" +
        '<p class="muted">' + esc(t("dl_all_d")) + "</p></div>" +
        '<span class="chip chip-count">' + esc(t("dl_all_n", { n: n })) + "</span></div>" +
      (n ? "" : '<p class="note note-warn small">' + icon("alert") + "<span>" + esc(t("dl_none")) + "</span></p>") +
      '<button type="button" class="btn btn-primary dl-go" data-go="all"' + (n ? "" : ' disabled aria-disabled="true"') + ">" + icon("download") + esc(t("dl_all_btn")) + "</button>" +
      '<div class="dl-status" id="st-all" aria-live="polite"></div>' +
    "</section>";
  }

  function selCard() {
    var sel = getSel();
    var body = sel.length
      ? '<ul class="dl-list">' + sel.map(function (id) {
          var s = K.scriptById(id);
          return '<li><span class="dl-li-icon">' + icon("terminal") + "</span>" +
            '<span class="dl-li-text"><a href="' + esc(K.toolHref(s.id)) + '">' + esc(pick(s.name)) + "</a>" +
            '<span class="muted small">' + esc(K.catName(s.category)) + (s.version ? ' · <span class="ltr">v' + esc(s.version) + "</span>" : "") + "</span></span>" +
            '<button type="button" class="icon-btn dl-rm" data-rm="' + esc(s.id) + '" aria-label="' + esc(t("dl_sel_remove", { name: pick(s.name) })) + '">' + icon("x") + "</button></li>";
        }).join("") + "</ul>" +
        '<a class="dl-edit small" href="tools.html">' + esc(t("dl_sel_edit")) + icon("arrow", "flip") + "</a>"
      : '<p class="muted">' + esc(t("dl_sel_empty")) + '</p><a class="btn" href="tools.html">' + esc(t("dl_sel_choose")) + icon("arrow", "flip") + "</a>";
    return '<section class="dl-card" aria-labelledby="dl-sel-t">' +
      '<div class="dl-card-head"><span class="card-icon">' + icon("check") + "</span><div>" +
        '<h2 id="dl-sel-t">' + esc(t("dl_sel_t")) + "</h2>" +
        '<p class="muted">' + esc(t("dl_sel_d")) + "</p></div>" +
        '<span class="chip chip-count">' + esc(t("sel_count", { n: sel.length })) + "</span></div>" +
      '<div class="dl-sel-body">' + body + "</div>" +
      (sel.length ? '<button type="button" class="btn btn-primary dl-go" data-go="sel">' + icon("download") + esc(t("dl_sel_btn")) + "</button>" : "") +
      '<div class="dl-status" id="st-sel" aria-live="polite"></div>' +
    "</section>";
  }

  function insideHtml() {
    var f = getFormat(), start = f === "txt" ? "Start.txt" : "Start.ps1";
    var row = function (ic, name, note, cls) {
      return '<li class="' + (cls || "") + '">' + icon(ic) + '<span class="mono">' + esc(name) + '</span><span class="muted small">' + esc(note) + "</span></li>";
    };
    return '<section class="dl-info" aria-labelledby="dl-in-t">' +
      '<div class="dl-info-box"><h2 id="dl-in-t">' + esc(t("dl_inside_t")) + "</h2>" +
        '<ul class="dl-tree">' +
          row("file", "M365-Support-Toolkit/", "", "is-root") +
          row("play", start, t("dl_inside_start"), "is-start") +
          row("file", "README.txt", t("dl_inside_readme")) +
          row("activity", "Users and Sign-in/ …", t("dl_inside_folder")) +
        "</ul></div>" +
      '<div class="dl-info-box"><h2>' + esc(t("dl_how_t")) + "</h2>" +
        '<ol class="dl-steps"><li>' + esc(t("dl_how1")) + "</li><li>" + esc(t(f === "txt" ? "dl_how2_txt" : "dl_how2_ps1")) + "</li><li>" + esc(t("dl_how3")) + "</li></ol>" +
        (f === "ps1" ? '<p class="note note-info small">' + icon("alert") + "<span>" + esc(t("dl_how_note")) + "</span></p>" : "") +
      "</div>" +
    "</section>";
  }

  /* ---------- Download ---------- */
  function status(id, html, kind) {
    var el = $("#" + id); if (!el) return;
    el.className = "dl-status" + (kind ? " is-" + kind : "");
    el.innerHTML = html;
  }
  function failList(list) {
    return '<ul class="dl-fail">' + list.map(function (s) {
      return '<li><a href="' + esc(Z.githubUrl(s)) + '" target="_blank" rel="noopener">' + esc(pick(s.name)) + " · " + esc(t("open_github")) + "</a></li>";
    }).join("") + "</ul>";
  }
  function go(which, btn) {
    var stId = which === "all" ? "st-all" : "st-sel";
    var ids = which === "all" ? Z.readyTools().map(function (s) { return s.id; }) : getSel();
    document.querySelectorAll(".dl-go").forEach(function (b) { b.disabled = true; });
    Z.downloadTools(ids, getFormat(), function (i, n) {
      status(stId, '<div class="dl-bar"><span style="width:' + Math.round(n ? i / n * 100 : 0) + '%"></span></div><span>' + esc(t("zip_loading", { i: i, n: n })) + "</span>");
    }, which === "all" ? "all" : "selection").then(function (r) {
      if (r.failed.length) status(stId, icon("alert") + "<div><p>" + esc(t("zip_partial", { ok: r.added.length, n: r.added.length + r.failed.length })) + "</p>" + failList(r.failed) + "</div>", "warn");
      else { status(stId, icon("check") + "<p>" + esc(t("zip_done", { n: r.added.length })) + "</p>", "ok"); toast(t("zip_done", { n: r.added.length })); }
    }, function (e) {
      var code = e && e.code;
      if (code === "failed") status(stId, icon("alert") + "<div><p>" + esc(t("zip_failed")) + "</p>" + failList(e.failed) + "</div>", "err");
      else status(stId, icon("alert") + "<p>" + esc(t(code === "busy" ? "zip_busy" : "zip_none")) + "</p>", "warn");
    }).then(function () {
      document.querySelectorAll(".dl-go").forEach(function (b) { b.disabled = b.getAttribute("data-go") === "all" && !Z.readyTools().length; });
    });
  }

  /* ---------- Page ---------- */
  function render() {
    var root = $("#dl-root");
    if (!root) return;
    document.title = t("dl_title") + " · " + t("site_name");
    root.innerHTML =
      '<div class="container">' +
        '<nav class="crumbs" aria-label="Breadcrumb"><a href="index.html">' + esc(t("crumb_home")) + "</a>" + icon("arrow", "flip") +
          '<span aria-current="page">' + esc(t("dl_title")) + "</span></nav>" +
        '<header class="page-head"><h1>' + esc(t("dl_title")) + '</h1><p class="muted">' + esc(t("dl_sub")) + "</p></header>" +
        formatHtml() +
        '<div class="dl-grid">' + allCard() + selCard() + "</div>" +
        insideHtml() +
      "</div>";

    root.querySelector(".dl-fmt-opts").addEventListener("click", function (e) {
      var b = e.target.closest("[data-fmt]"); if (!b || b.getAttribute("aria-checked") === "true") return;
      K.store("m365tk-format", b.getAttribute("data-fmt"));
      render();
      var nb = document.querySelector('.dl-fmt[data-fmt="' + b.getAttribute("data-fmt") + '"]'); if (nb) nb.focus();
    });
    root.querySelector(".dl-fmt-opts").addEventListener("keydown", function (e) {
      if (["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].indexOf(e.key) === -1) return;
      e.preventDefault();
      var other = document.querySelector('.dl-fmt[aria-checked="false"]'); if (other) other.click();
    });
    root.addEventListener("click", function (e) {
      var g = e.target.closest(".dl-go"); if (g && !g.disabled) { go(g.getAttribute("data-go"), g); return; }
      var rm = e.target.closest("[data-rm]");
      if (rm) {
        var id = rm.getAttribute("data-rm"), sel = getSel().filter(function (x) { return x !== id; });
        setSel(sel); toast(t("removed_sel")); render();
        var next = document.querySelector("[data-rm]") || document.querySelector("#dl-sel-t"); if (next && next.focus) next.focus();
      }
    });
  }

  // Selection changed in another tab (e.g. tools.html) -> refresh
  window.addEventListener("storage", function (e) { if (e.key === "m365tk-selection" || e.key === "m365tk-format") render(); });

  K.renderPage = render;
})();
