/* M365 Support Toolkit — All tools page (tools.html)
   File: assets/tools.js   Version: 1.3.0-preview
   Filters (search, category, type, permission, works-on-many), cards, selection bar.
   Filters live in the address bar (?cat=users&type=check&q=...) so a link opens the same view. */
(function () {
  "use strict";
  var K = window.M365TK;
  if (!K) return;
  var DATA = K.DATA;
  var t = K.t, esc = K.esc, pick = K.pick, icon = K.icon, toast = K.toast;

  var f = readUrl();          // current filters
  var built = false;          // the page shell is built once per language

  function $(s, r) { return (r || document).querySelector(s); }
  function isReady(s) { return s.status === "ready"; }

  /* ---------- Filters <-> address bar ---------- */
  function readUrl() {
    var p = new URLSearchParams(location.search);
    var type = p.get("type");
    return { q: p.get("q") || "", cat: p.get("cat") || "", type: type === "check" || type === "fix" ? type : "", role: p.get("role") || "", many: p.get("many") === "1" };
  }
  function writeUrl() {
    try {
      var u = new URL(location.href);
      [["q", f.q], ["cat", f.cat], ["type", f.type], ["role", f.role], ["many", f.many ? "1" : ""]].forEach(function (kv) {
        if (kv[1]) u.searchParams.set(kv[0], kv[1]); else u.searchParams.delete(kv[0]);
      });
      history.replaceState(null, "", u.pathname + u.search + u.hash);
    } catch (e) {}
  }
  function anyFilter() { return !!(f.q || f.cat || f.type || f.role || f.many); }

  /* ---------- Selection (shared with the tool page and the Downloads page) ---------- */
  function getSel() {
    var a; try { a = JSON.parse(K.store("m365tk-selection") || "[]"); } catch (e) { a = []; }
    return a.filter(function (id) { var s = K.scriptById(id); return s && isReady(s); });
  }
  function setSel(a) { K.store("m365tk-selection", JSON.stringify(a)); }
  function getFormat() { return K.store("m365tk-format") === "txt" ? "txt" : "ps1"; }

  /* ---------- Matching ---------- */
  function searchIds(q) {
    // Tools found directly + tools linked to matching problems ("emails go to spam" -> the right tool)
    var ids = {};
    K.search(q).forEach(function (e) {
      if (e.kind === "tool") ids[e.item.id] = true;
      else (e.item.tools || []).forEach(function (id) { ids[id] = true; });
    });
    return ids;
  }
  function filtered() {
    var ids = f.q.trim() ? searchIds(f.q) : null;
    return DATA.scripts.filter(function (s) {
      if (ids && !ids[s.id]) return false;
      if (f.cat && s.category !== f.cat) return false;
      if (f.type && s.type !== f.type) return false;
      if (f.role && s.role !== f.role) return false;
      if (f.many && !((s.targets || []).length > 1)) return false;
      return true;
    });
  }
  function roles() {
    var r = [];
    DATA.scripts.forEach(function (s) { if (s.role && r.indexOf(s.role) === -1) r.push(s.role); });
    return r.sort();
  }

  /* ---------- Shell (title + filters) ---------- */
  function buildShell(root) {
    var catBtns = '<button type="button" class="fchip" data-cat="" aria-pressed="' + (!f.cat) + '">' + esc(t("f_all")) + ' <span class="fchip-n">' + DATA.scripts.length + "</span></button>" +
      DATA.categories.map(function (c) {
        var n = K.scriptsIn(c.id).length;
        return '<button type="button" class="fchip' + (n ? "" : " is-empty") + '" data-cat="' + esc(c.id) + '" aria-pressed="' + (f.cat === c.id) + '">' +
          icon(c.icon) + esc(pick(c.name)) + ' <span class="fchip-n">' + n + "</span></button>";
      }).join("");
    var typeBtns = [["", "f_all"], ["check", "f_type_check"], ["fix", "f_type_fix"]].map(function (x) {
      return '<button type="button" data-type="' + x[0] + '" aria-pressed="' + (f.type === x[0]) + '">' + esc(t(x[1])) + "</button>";
    }).join("");
    var roleOpts = '<option value="">' + esc(t("f_role_any")) + "</option>" + roles().map(function (r) {
      return '<option value="' + esc(r) + '"' + (f.role === r ? " selected" : "") + ">" + esc(r) + "</option>";
    }).join("");

    root.innerHTML =
      '<div class="container">' +
        '<nav class="crumbs" aria-label="Breadcrumb"><a href="index.html">' + esc(t("crumb_home")) + "</a>" + icon("arrow", "flip") +
          '<span aria-current="page">' + esc(t("tools_title")) + "</span></nav>" +
        '<header class="page-head"><h1>' + esc(t("tools_title")) + '</h1><p class="muted">' + esc(t("tools_sub")) + "</p></header>" +

        '<div class="filters" role="search">' +
          '<div class="fsearch">' + icon("search") +
            '<label for="f-q" class="sr-only">' + esc(t("f_search_label")) + "</label>" +
            '<input id="f-q" type="search" autocomplete="off" spellcheck="false" placeholder="' + esc(t("f_search_ph")) + '" value="' + esc(f.q) + '">' +
          "</div>" +
          '<div class="frow" role="group" aria-label="' + esc(t("f_cat")) + '"><span class="flabel">' + esc(t("f_cat")) + '</span><div class="fchips" id="f-cats">' + catBtns + "</div></div>" +
          '<div class="frow frow-wrap">' +
            '<div class="fgroup" role="group" aria-label="' + esc(t("f_type")) + '"><span class="flabel">' + esc(t("f_type")) + '</span><div class="seg" id="f-type">' + typeBtns + "</div></div>" +
            '<div class="fgroup"><label class="flabel" for="f-role">' + esc(t("f_role")) + '</label><select id="f-role" class="fselect">' + roleOpts + "</select></div>" +
            '<label class="fcheck"><input type="checkbox" id="f-many"' + (f.many ? " checked" : "") + ">" + icon("users") + "<span>" + esc(t("f_many")) + "</span></label>" +
            '<button type="button" class="btn btn-sm flink" id="f-clear">' + icon("x") + esc(t("f_clear")) + "</button>" +
          "</div>" +
        "</div>" +

        '<p class="fcount" id="f-count" aria-live="polite"></p>' +
        '<div id="results"></div>' +
      "</div>" +

      '<div class="selbar" id="selbar" hidden>' +
        '<div class="container selbar-row">' +
          '<strong id="sel-count"></strong>' +
          '<div class="seg seg-sm" id="sel-format" role="radiogroup" aria-label="' + esc(t("sel_format")) + '">' +
            ["ps1", "txt"].map(function (x) { return '<button type="button" role="radio" data-fmt="' + x + '" aria-checked="' + (getFormat() === x) + '"><span class="ltr">.' + x + "</span></button>"; }).join("") +
          "</div>" +
          '<button type="button" class="btn btn-primary" id="sel-dl">' + icon("download") + esc(t("sel_download")) + "</button>" +
          '<button type="button" class="btn" id="sel-clear">' + esc(t("sel_clear")) + "</button>" +
        "</div>" +
      "</div>";

    // Events
    var q = $("#f-q"), timer;
    q.addEventListener("input", function () { clearTimeout(timer); timer = setTimeout(function () { f.q = q.value; update(); }, 120); });
    q.addEventListener("keydown", function (e) { if (e.key === "Escape" && q.value) { q.value = ""; f.q = ""; update(); } });
    $("#f-cats").addEventListener("click", function (e) {
      var b = e.target.closest("[data-cat]"); if (!b) return;
      f.cat = b.getAttribute("data-cat"); syncPressed(); update();
    });
    $("#f-type").addEventListener("click", function (e) {
      var b = e.target.closest("[data-type]"); if (!b) return;
      f.type = b.getAttribute("data-type"); syncPressed(); update();
    });
    $("#f-role").addEventListener("change", function (e) { f.role = e.target.value; update(); });
    $("#f-many").addEventListener("change", function (e) { f.many = e.target.checked; update(); });
    $("#f-clear").addEventListener("click", function () {
      f = { q: "", cat: "", type: "", role: "", many: false };
      q.value = ""; $("#f-role").value = ""; $("#f-many").checked = false; syncPressed(); update(); q.focus();
    });
    $("#sel-format").addEventListener("click", function (e) {
      var b = e.target.closest("[data-fmt]"); if (!b) return;
      K.store("m365tk-format", b.getAttribute("data-fmt"));
      document.querySelectorAll("#sel-format [data-fmt]").forEach(function (x) { x.setAttribute("aria-checked", String(x === b)); });
    });
    $("#sel-dl").addEventListener("click", function () {
      var btn = this, Z = window.M365ZIP;
      if (!Z || btn.disabled) return;
      btn.disabled = true;
      Z.downloadTools(getSel(), getFormat(), function (i, n) { $("#sel-count").textContent = t("zip_loading", { i: i, n: n }); }, "selection")
        .then(function (r) {
          toast(r.failed.length ? t("zip_partial", { ok: r.added.length, n: r.added.length + r.failed.length }).replace(/[:：]\s*$/, ".") : t("zip_done", { n: r.added.length }));
        }, function (e) {
          var c = e && e.code;
          toast(t(c === "failed" ? "zip_failed" : c === "busy" ? "zip_busy" : "zip_none"));
        })
        .then(function () { btn.disabled = false; updateSelbar(); });
    });
    $("#sel-clear").addEventListener("click", function () { setSel([]); update(); });
    $("#results").addEventListener("change", function (e) {
      var cb = e.target.closest('input[data-sel]'); if (!cb) return;
      var id = cb.getAttribute("data-sel"), sel = getSel(), i = sel.indexOf(id);
      if (cb.checked && i === -1) sel.push(id); if (!cb.checked && i > -1) sel.splice(i, 1);
      setSel(sel);
      var card = cb.closest(".tcard"); if (card) card.classList.toggle("is-selected", cb.checked);
      updateSelbar();
    });
  }
  function syncPressed() {
    document.querySelectorAll("#f-cats [data-cat]").forEach(function (b) { b.setAttribute("aria-pressed", String(b.getAttribute("data-cat") === f.cat)); });
    document.querySelectorAll("#f-type [data-type]").forEach(function (b) { b.setAttribute("aria-pressed", String(b.getAttribute("data-type") === f.type)); });
  }

  /* ---------- Results ---------- */
  function cardHtml(s) {
    var ready = isReady(s), sel = getSel().indexOf(s.id) > -1;
    var badge = s.type === "fix"
      ? '<span class="badge badge-fix">' + icon("wrench") + esc(t("badge_fix")) + "</span>"
      : '<span class="badge badge-read">' + icon("eye") + esc(t("badge_read")) + "</span>";
    var version = s.version ? '<span class="ltr">v' + esc(s.version) + "</span>" : '<span class="chip chip-planned">' + esc(t("version_planned")) + "</span>";
    var many = (s.targets || []).length > 1 ? '<span class="chip chip-many">' + icon("users") + esc(t("tg_short")) + "</span>" : "";
    return '<article class="tcard' + (sel ? " is-selected" : "") + '">' +
      '<div class="tcard-top"><span class="card-icon">' + (K.cardIcon?K.cardIcon("file"):icon("file")) + "</span>" +
        '<div class="tcard-title"><h3><a class="stretch" href="' + esc(K.toolHref(s.id)) + '">' + esc(pick(s.name)) + "</a></h3>" + badge + "</div></div>" +
      "<p>" + esc(pick(s.summary)) + "</p>" +
      '<div class="tcard-meta"><span class="mono ltr">' + esc(s.file) + "</span>" + version + many + "</div>" +
      '<div class="tcard-foot">' +
        '<label class="tsel' + (ready ? "" : " is-disabled") + '"' + (ready ? "" : ' title="' + esc(t("card_not_ready")) + '"') + ">" +
          '<input type="checkbox" data-sel="' + esc(s.id) + '"' + (sel ? " checked" : "") + (ready ? "" : " disabled") + ">" +
          "<span>" + esc(ready ? t("card_select") : t("card_not_ready")) + "</span></label>" +
        '<span class="card-go">' + esc(t("card_open")) + icon("arrow", "flip") + "</span>" +
      "</div>" +
    "</article>";
  }

  function update() {
    writeUrl();
    var list = filtered(), out = "";
    if (!list.length) {
      var emptyCat = f.cat && !f.q && !f.type && !f.role && !f.many;
      out = '<div class="empty-state">' + icon(emptyCat ? "activity" : "search") +
        "<h2>" + esc(emptyCat ? K.catName(f.cat) : t("empty_t")) + "</h2><p>" + esc(emptyCat ? t("empty_cat") : t("empty_d")) + "</p>" +
        (anyFilter() ? '<button type="button" class="btn" id="empty-clear">' + esc(t("f_clear")) + "</button>" : "") + "</div>";
    } else {
      DATA.categories.forEach(function (c) {
        var inCat = list.filter(function (s) { return s.category === c.id; });
        if (!inCat.length) return;
        out += '<section class="tgroup" aria-labelledby="g-' + esc(c.id) + '"><h2 id="g-' + esc(c.id) + '">' + icon(c.icon) + esc(pick(c.name)) +
          ' <span class="chip chip-count">' + esc(K.countTools(inCat.length)) + "</span></h2>" +
          '<div class="grid grid-tools">' + inCat.map(cardHtml).join("") + "</div></section>";
      });
    }
    $("#results").innerHTML = out;
    var ec = $("#empty-clear"); if (ec) ec.addEventListener("click", function () { $("#f-clear").click(); });
    $("#f-count").textContent = t("f_shown", { shown: list.length, total: DATA.scripts.length });
    $("#f-clear").hidden = !anyFilter();
    updateSelbar();
  }

  function updateSelbar() {
    var n = getSel().length, bar = $("#selbar");
    if (!bar) return;
    bar.hidden = n === 0;
    document.body.classList.toggle("has-selbar", n > 0);
    $("#sel-count").textContent = t("sel_count", { n: n });
  }

  function render() {
    var root = $("#tools-root");
    if (!root) return;
    document.title = t("tools_title") + " · " + t("site_name");
    buildShell(root);
    built = true;
    update();
  }

  K.renderPage = render;
})();
