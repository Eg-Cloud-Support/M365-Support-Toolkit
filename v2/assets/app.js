/* M365 Support Toolkit — shared logic for every page
   File: assets/app.js   Version: 1.5.0-preview
   Header, footer, language, theme, search, and the home page. */
(function () {
  "use strict";

  var APP_VERSION = "1.5.0-preview";
  // Pages that exist right now. Links to other pages show "still being built".
  var READY_PAGES = ["index.html", "tool.html", "tools.html", "downloads.html", "report-viewer.html"];
  var LANGS = ["en", "eg"];

  var I18N = window.M365TK_I18N || {};
  var DATA = window.M365TK_DATA || { config: {}, categories: [], problems: [], scripts: [] };

  /* ---------- Small helpers ---------- */
  function $(sel, root) { return (root || document).querySelector(sel); }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
  function store(key, val) { try { if (val === undefined) return localStorage.getItem(key); localStorage.setItem(key, val); } catch (e) { return null; } }
  function pick(obj) { if (!obj) return ""; return keepTogether(obj[state.lang] || obj.en || ""); }
  // Product names must never break across two lines (e.g. "Microsoft" / "365")
  function keepTogether(s) { return String(s).replace(/Microsoft 365/g, "Microsoft\u00A0365").replace(/Entra ID/g, "Entra\u00A0ID"); }

  /* ---------- Icons (simple line icons) ---------- */
  var ICONS = {
    terminal: '<polyline points="4 17 10 11 4 5"/><line x1="12" y1="19" x2="20" y2="19"/>',
    search: '<circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/>',
    x: '<path d="M18 6 6 18M6 6l12 12"/>',
    menu: '<path d="M3 6h18M3 12h18M3 18h18"/>',
    sun: '<circle cx="12" cy="12" r="5"/><path d="M12 1v2M12 21v2M4.22 4.22l1.42 1.42M18.36 18.36l1.42 1.42M1 12h2M21 12h2M4.22 19.78l1.42-1.42M18.36 5.64l1.42-1.42"/>',
    moon: '<path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/>',
    monitor: '<rect x="2" y="3" width="20" height="14" rx="2"/><path d="M8 21h8M12 17v4"/>',
    arrow: '<path d="M5 12h14M12 5l7 7-7 7"/>',
    user: '<path d="M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2"/><circle cx="12" cy="7" r="4"/>',
    userx: '<path d="M16 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="8.5" cy="7" r="4"/><path d="M18 8l5 5M23 8l-5 5"/>',
    users: '<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87M16 3.13a4 4 0 0 1 0 7.75"/>',
    mail: '<path d="M4 4h16a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2z"/><polyline points="22,6 12,13 2,6"/>',
    key: '<circle cx="7.5" cy="15.5" r="5.5"/><path d="M11.5 11.5 21 2M17 6l3 3M14.5 8.5l3 3"/>',
    shield: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>',
    activity: '<polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/>',
    message: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
    globe: '<circle cx="12" cy="12" r="10"/><path d="M2 12h20M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z"/>',
    login: '<path d="M15 3h4a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-4"/><polyline points="10 17 15 12 10 7"/><line x1="15" y1="12" x2="3" y2="12"/>',
    lock: '<rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/>',
    send: '<path d="M22 2 11 13M22 2l-7 20-4-9-9-4 20-7z"/>',
    alert: '<path d="M10.29 3.86 1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><path d="M12 9v4M12 17h.01"/>',
    eye: '<path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/>',
    wrench: '<path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>',
    check: '<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/>',
    undo: '<path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-15-6.7L3 13"/>',
    play: '<circle cx="12" cy="12" r="10"/><polygon points="10 8 16 12 10 16 10 8"/>',
    file: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><path d="M16 13H8M16 17H8M10 9H8"/>',
    clipboard: '<path d="M16 4h2a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h2"/><rect x="8" y="2" width="8" height="4" rx="1"/>',
    download: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>'
  };
  function cardIcon(name) {
      var map = {"activity": ["Pulse", "pulse"], "user": ["Person", "person"], "userx": ["Person Delete", "person_delete"], "users": ["People", "people"], "mail": ["Mail", "mail"], "key": ["Key", "key"], "shield": ["Shield", "shield"], "message": ["Chat", "chat"], "globe": ["Globe", "globe"], "login": ["Person Arrow Right", "person_arrow_right"], "lock": ["Lock Closed", "lock_closed"], "send": ["Send", "send"], "alert": ["Warning", "warning"], "eye": ["Eye", "eye"], "wrench": ["Wrench", "wrench"], "file": ["Document", "document"], "play": ["Play Circle", "play_circle"]};
      var item = map[name];
      if (!item) return icon(name);
      var url = "https://raw.githubusercontent.com/microsoft/fluentui-system-icons/main/assets/" + encodeURIComponent(item[0]) + "/SVG/ic_fluent_" + item[1] + "_24_regular.svg";
      return '<img class="fluent-card-icon" src="' + url + '" alt="" loading="lazy" onerror="this.hidden=true;this.nextElementSibling.hidden=false">' + '<span class="fluent-fallback" hidden>' + icon(name) + '</span>';
    }
    function icon(name, cls) {
    return '<svg class="icon' + (cls ? " " + cls : "") + '" viewBox="0 0 24 24" aria-hidden="true" focusable="false">' + (ICONS[name] || "") + "</svg>";
  }

  /* ---------- State: language + theme ---------- */
  var state = { lang: "en", theme: "auto" };

  function detectLang() {
    var p = new URLSearchParams(location.search).get("lang");
    if (p === "ar") return "eg"; if (p && LANGS.indexOf(p) > -1) return p;
    var s = store("m365tk-lang");
    if (s === "ar") return "eg"; if (s && LANGS.indexOf(s) > -1) return s;
    return (navigator.language || "").toLowerCase().indexOf("ar") === 0 ? "eg" : "en";
  }

  function t(key, vars) {
    var dict = I18N[state.lang] || {};
    var s = dict[key];
    if (s == null) s = (I18N.en || {})[key];
    if (s == null) s = key;
    if (vars) Object.keys(vars).forEach(function (k) { s = s.split("{" + k + "}").join(vars[k]); });
    return keepTogether(s);
  }

  // "3 tools" with correct plural in every language
  function countTools(n) {
    if (state.lang === "en") return n === 1 ? "1 tool" : n + " tools";
    var two = state.lang === "ar" ? "أداتان" : "أداتين";
    if (n === 1) return "أداة واحدة";
    if (n === 2) return two;
    if (n >= 3 && n <= 10) return n + " أدوات";
    return n + " أداة";
  }

  function applyLang() {
    var html = document.documentElement;
    html.lang = state.lang === "en" ? "en" : (state.lang === "eg" ? "ar-EG" : "ar");
    html.dir = state.lang === "en" ? "ltr" : "rtl";
    // Keep ?lang= in the address bar so a copied link opens in the same language
    try {
      var u = new URL(location.href);
      u.searchParams.set("lang", state.lang);
      history.replaceState(null, "", u.pathname + u.search + u.hash);
    } catch (e) { /* file:// on some browsers */ }
  }

  function applyTheme() {
    var html = document.documentElement;
    if (state.theme === "auto") html.removeAttribute("data-theme");
    else html.setAttribute("data-theme", state.theme);
    var meta = $('meta[name="theme-color"]');
    if (meta) {
      var dark = state.theme === "dark" || (state.theme === "auto" && window.matchMedia && matchMedia("(prefers-color-scheme: dark)").matches);
      meta.setAttribute("content", dark ? "#161616" : "#ffffff");
    }
  }

  /* ---------- Header + footer (same on every page) ---------- */
  var NAV = [
    { href: "index.html", key: "nav_home" },
    { href: "tools.html", key: "nav_tools" },
    { href: "how-to-run.html", key: "nav_howto" },
    { href: "report-viewer.html", key: "nav_reports" },
    { href: "online-tools.html", key: "nav_online" },
    { href: "downloads.html", key: "nav_downloads" }
  ];
  function currentPage() {
    var f = location.pathname.split("/").pop() || "index.html";
    return f === "tool.html" ? "tools.html" : f;   // a tool page belongs under "All tools"
  }

  function renderHeader() {
    var el = $("#site-header");
    if (!el) return;
    var cur = currentPage();
    var links = NAV.map(function (n) {
      return '<a href="' + n.href + '"' + (n.href === cur ? ' aria-current="page"' : "") + ">" + esc(t(n.key)) + "</a>";
    }).join("");
    var langBtns = LANGS.map(function (l) {
      return '<button type="button" data-lang="' + l + '" aria-pressed="' + (l === state.lang) + '"' + (l === "en" ? ' lang="en"' : ' lang="ar"') + ">" +
        esc(l === "en" ? "EN" : (l === "ar" ? "عربي" : "عربي")) + "</button>";
    }).join("");
    var themeIcon = state.theme === "light" ? "sun" : (state.theme === "dark" ? "moon" : "monitor");
    var themeLabel = t("theme_" + state.theme);

    el.className = "site-header";
    el.innerHTML =
      '<div class="container header-row">' +
        '<a class="brand" href="index.html" aria-label="' + esc(t("site_name")) + '">' +
          '<span class="brand-mark">' + icon("terminal") + "</span>" +
          '<span class="brand-name ltr">' + esc(t("site_name")) + "</span></a>" +
        '<nav class="main-nav" aria-label="' + esc(t("menu")) + '">' + links + "</nav>" +
        '<div class="header-tools">' +
          '<div class="lang-switch" role="group" aria-label="' + esc(t("lang_btn")) + '">' + langBtns + "</div>" +
          '<button type="button" class="icon-btn" id="theme-btn" aria-label="' + esc(themeLabel) + '" title="' + esc(themeLabel) + '">' + icon(themeIcon) + "</button>" +
          '<button type="button" class="icon-btn menu-btn" id="menu-btn" aria-expanded="false" aria-controls="mobile-nav" aria-label="' + esc(t("menu")) + '">' + icon("menu") + "</button>" +
        "</div>" +
      "</div>" +
      '<nav class="mobile-nav" id="mobile-nav" aria-label="' + esc(t("menu")) + '">' + links + "</nav>";

    el.querySelectorAll("[data-lang]").forEach(function (b) {
      b.addEventListener("click", function () { setLang(b.getAttribute("data-lang")); });
    });
    $("#theme-btn", el).addEventListener("click", function () {
      state.theme = state.theme === "auto" ? "light" : (state.theme === "light" ? "dark" : "auto");
      store("m365tk-theme", state.theme);
      applyTheme();
      renderHeader();
      var b = $("#theme-btn"); if (b) b.focus();
      toast(t("theme_" + state.theme));
    });
    var mb = $("#menu-btn", el), mn = $("#mobile-nav", el);
    mb.addEventListener("click", function () {
      var open = mn.classList.toggle("open");
      mb.setAttribute("aria-expanded", String(open));
      mb.innerHTML = icon(open ? "x" : "menu");
    });
  }

  function renderFooter() {
    var el = $("#site-footer");
    if (!el) return;
    el.className = "site-footer";
    el.innerHTML =
      '<div class="container footer-row">' +
        '<p class="footer-privacy">' + icon("lock") + "<span>" + esc(t("footer_privacy")) + "</span></p>" +
        '<div class="footer-links">' +
          '<a href="whats-new.html">' + esc(t("nav_new")) + "</a>" +
          '<span>' + esc(t("footer_version")) + ' <span class="ltr">' + APP_VERSION + "</span></span>" +
        "</div>" +
      "</div>";
  }

  function applyStaticTexts() {
    document.querySelectorAll("[data-i18n]").forEach(function (n) { n.textContent = t(n.getAttribute("data-i18n")); });
    document.querySelectorAll("[data-i18n-ph]").forEach(function (n) { n.setAttribute("placeholder", t(n.getAttribute("data-i18n-ph"))); });
    document.querySelectorAll("[data-i18n-aria]").forEach(function (n) { n.setAttribute("aria-label", t(n.getAttribute("data-i18n-aria"))); });
    var title = document.body.getAttribute("data-title-key");
    document.title = (title ? t(title) + " · " : "") + t("site_name");
  }

  /* ---------- Toast + "still being built" links ---------- */
  var toastTimer;
  function toast(msg) {
    var el = $("#toast");
    if (!el) return;
    el.textContent = msg;
    el.classList.add("show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { el.classList.remove("show"); }, 2600);
  }
  function isReady(href) {
    // Anything with a scheme (https:, mailto:, blob: for downloads ...) is not one of our pages
    if (!href || href.charAt(0) === "#" || /^[a-z][a-z0-9+.-]*:/i.test(href)) return true;
    var file = href.split("?")[0].split("#")[0] || "index.html";
    return READY_PAGES.indexOf(file) > -1;
  }
  document.addEventListener("click", function (e) {
    var a = e.target.closest && e.target.closest("a[href]");
    if (!a || a.hasAttribute("download")) return;
    if (!isReady(a.getAttribute("href"))) { e.preventDefault(); toast(t("soon_toast")); }
  });

  /* ---------- Data helpers ---------- */
  function scriptById(id) { for (var i = 0; i < DATA.scripts.length; i++) if (DATA.scripts[i].id === id) return DATA.scripts[i]; return null; }
  function scriptsIn(catId) { return DATA.scripts.filter(function (s) { return s.category === catId; }); }
  function availableTools(problem) { return (problem.tools || []).map(scriptById).filter(Boolean); }
  function toolHref(id) { return "tool.html?id=" + encodeURIComponent(id); }
  function catHref(id) { return "tools.html?cat=" + encodeURIComponent(id); }
  function catName(id) { for (var i = 0; i < DATA.categories.length; i++) if (DATA.categories[i].id === id) return pick(DATA.categories[i].name); return ""; }

  /* ---------- Search (understands the problem, in all 3 languages) ---------- */
  function norm(s) {
    return String(s || "").toLowerCase()
      .replace(/[\u064B-\u065F\u0670\u0640]/g, "")   // Arabic marks + tatweel
      .replace(/[أإآٱ]/g, "ا").replace(/ة/g, "ه").replace(/ى/g, "ي").replace(/ؤ/g, "و").replace(/ئ/g, "ي")
      .replace(/[-_'’"“”.,!?؟،:;()\/]+/g, " ")
      .replace(/\s+/g, " ").trim();
  }
  var STOP = ["the", "a", "an", "to", "is", "are", "my", "our", "i", "of", "for", "in", "on", "and", "or", "not", "dont", "can", "cant", "في", "من", "على", "عن", "الى", "ان", "مش", "لا", "ما", "و", "يا", "انا", "عايز", "عاوز", "محتاج"];
  function tokens(s) {
    return norm(s).split(" ").map(function (w) {
      if (w.length > 4 && w.indexOf("ال") === 0) w = w.slice(2);           // ال
      if (w.length > 4 && /^(بال|وال|لل)/.test(w)) w = w.slice(3);
      return w;
    }).filter(function (w) { return w.length > 1 && STOP.indexOf(w) === -1; });
  }
  function haystack(item) {
    var parts = [];
    ["title", "name", "summary", "desc"].forEach(function (k) { if (item[k]) LANGS.forEach(function (l) { parts.push(item[k][l]); }); });
    if (item.keywords) LANGS.forEach(function (l) { (item.keywords[l] || []).forEach(function (k) { parts.push(k); }); });
    if (item.id) parts.push(item.id.replace(/-/g, " ")); if (item.file) parts.push(item.file);
    return norm(parts.join(" | "));
  }
  var INDEX = null;
  function buildIndex() {
    INDEX = [];
    DATA.problems.forEach(function (p) { INDEX.push({ kind: "problem", item: p, hay: haystack(p) }); });
    DATA.scripts.forEach(function (s) { INDEX.push({ kind: "tool", item: s, hay: haystack(s) }); });
  }
  function search(q) {
    if (!INDEX) buildIndex();
    var qn = norm(q), qt = tokens(q);
    if (!qn) return [];
    if (!qt.length) qt = [qn];
    var out = [];
    INDEX.forEach(function (e) {
      var score = 0, hit = 0;
      if (e.hay.indexOf(qn) > -1) score += 10;
      qt.forEach(function (w) {
        if (e.hay.indexOf(w) > -1) { hit++; score += w.length > 3 ? 3 : 1; }
        else if (w.length > 4 && e.hay.indexOf(w.slice(0, -1)) > -1) { hit++; score += 1; } // tiny typo/plural tolerance
      });
      var need = qt.length <= 2 ? 1 : Math.ceil(qt.length / 2);
      if (score >= 10 || hit >= need) {
        if (e.kind === "tool") score += 1;
        if (e.kind === "problem" && !availableTools(e.item).length) score -= 2;
        out.push({ e: e, score: score });
      }
    });
    out.sort(function (a, b) { return b.score - a.score; });
    return out.slice(0, 8).map(function (o) { return o.e; });
  }

  function initSearch() {
    var wrap = $("#search");
    if (!wrap) return;
    var input = $("#search-input", wrap), list = $("#search-results", wrap), clear = $("#search-clear", wrap), live = $("#search-live");
    var active = -1, items = [];

    function close() { wrap.classList.remove("open"); input.setAttribute("aria-expanded", "false"); input.removeAttribute("aria-activedescendant"); active = -1; }
    function setActive(i) {
      items.forEach(function (n, k) { n.classList.toggle("active", k === i); n.setAttribute("aria-selected", String(k === i)); });
      active = i;
      if (i > -1 && items[i]) { input.setAttribute("aria-activedescendant", items[i].id); items[i].scrollIntoView({ block: "nearest" }); }
    }
    function row(e, i) {
      var it = e.item, href, title, sub, ic, soon = false, right = "";
      if (e.kind === "problem") {
        var tools = availableTools(it);
        soon = !tools.length;
        href = soon ? catHref(it.category) : toolHref(tools[0].id);
        title = pick(it.title); ic = it.icon;
        sub = soon ? t("soon") : pick(tools[0].name);
      } else {
        href = toolHref(it.id); title = pick(it.name); ic = "terminal";
        sub = catName(it.category) + " · " + it.file;
        right = it.type === "fix" ? '<span class="badge badge-fix">' + icon("wrench") + esc(t("badge_fix")) + "</span>"
                                  : '<span class="badge badge-read">' + icon("eye") + esc(t("badge_read")) + "</span>";
      }
      return '<a role="option" id="sr-' + i + '" aria-selected="false" class="result' + (soon ? " is-soon" : "") + '" href="' + esc(href) + '">' +
        '<span class="result-icon">' + icon(ic) + "</span>" +
        '<span class="result-text"><span class="result-title">' + esc(title) + '</span><span class="result-sub">' + esc(sub) + "</span></span>" + right + "</a>";
    }
    function render() {
      var q = input.value;
      wrap.classList.toggle("has-text", !!q);
      if (!q.trim()) { close(); list.innerHTML = ""; live.textContent = ""; return; }
      var res = search(q), html = "", i = 0;
      var probs = res.filter(function (e) { return e.kind === "problem"; }), tools = res.filter(function (e) { return e.kind === "tool"; });
      if (!res.length) html = '<div class="results-empty">' + esc(t("search_none")) + "</div>";
      if (probs.length) { html += '<div class="results-group" role="presentation">' + esc(t("search_group_problems")) + "</div>"; probs.forEach(function (e) { html += row(e, i++); }); }
      if (tools.length) { html += '<div class="results-group" role="presentation">' + esc(t("search_group_tools")) + "</div>"; tools.forEach(function (e) { html += row(e, i++); }); }
      list.innerHTML = html;
      items = Array.prototype.slice.call(list.querySelectorAll(".result"));
      wrap.classList.add("open"); input.setAttribute("aria-expanded", "true");
      setActive(-1);
      live.textContent = res.length ? t("search_results", { n: res.length }) : t("search_none");
    }
    input.addEventListener("input", render);
    input.addEventListener("focus", function () { if (input.value.trim()) render(); });
    input.addEventListener("keydown", function (e) {
      if (e.key === "ArrowDown") { e.preventDefault(); if (items.length) setActive((active + 1) % items.length); }
      else if (e.key === "ArrowUp") { e.preventDefault(); if (items.length) setActive(active <= 0 ? items.length - 1 : active - 1); }
      else if (e.key === "Enter") { var target = items[active > -1 ? active : 0]; if (target) { e.preventDefault(); target.click(); } }
      else if (e.key === "Escape") { if (wrap.classList.contains("open")) close(); else { input.value = ""; render(); } }
    });
    clear.addEventListener("click", function () { input.value = ""; render(); input.focus(); });
    document.addEventListener("click", function (e) { if (!wrap.contains(e.target) && !(e.target.closest && e.target.closest(".example"))) close(); });
    document.addEventListener("keydown", function (e) {
      var tag = (document.activeElement && document.activeElement.tagName) || "";
      if (e.key === "/" && tag !== "INPUT" && tag !== "TEXTAREA") { e.preventDefault(); input.focus(); }
    });
    wrap._render = render;
  }

  /* ---------- Home page ---------- */
  function renderHome() {
    var preview = !!(DATA.config && DATA.config.previewMode);

    // Stats line under the search
    var stats = $("#hero-stats");
    if (stats) stats.innerHTML =
      "<span>" + icon("check") + esc(countTools(DATA.scripts.length)) + "</span>" +
      "<span>" + icon("check") + esc(t("stats_langs")) + "</span>" +
      "<span>" + icon("check") + esc(t("stats_free")) + "</span>";

    // Example searches under the search box (click = fill the search)
    var ex = $("#examples");
    if (ex) {
      ex.innerHTML = "<span>" + esc(t("examples_label")) + "</span>" + [1, 2, 3].map(function (i) {
        return '<button type="button" class="example" data-ex="' + i + '">' + esc(t("ex" + i)) + "</button>";
      }).join("");
      ex.querySelectorAll(".example").forEach(function (b) {
        b.addEventListener("click", function () {
          var inp = $("#search-input"); inp.value = b.textContent; inp.focus();
          var s2 = $("#search"); if (s2 && s2._render) s2._render();
        });
      });
    }

    // Problem cards
    var pg = $("#problem-grid");
    if (pg) {
      pg.innerHTML = DATA.problems.map(function (p) {
        var tools = availableTools(p);
        if (!tools.length && !preview) return "";
        if (!tools.length) {
          return '<div class="card is-soon" aria-disabled="true">' +
            '<span class="card-icon">' + cardIcon(p.icon) + "</span>" +
            "<h3>" + esc(pick(p.title)) + "</h3><p>" + esc(pick(p.desc)) + "</p>" +
            '<div class="card-foot"><span class="chip chip-soon">' + esc(t("soon")) + "</span></div></div>";
        }
        return '<a class="card" href="' + esc(toolHref(tools[0].id)) + '">' +
          '<span class="card-icon">' + cardIcon(p.icon) + "</span>" +
          "<h3>" + esc(pick(p.title)) + "</h3><p>" + esc(pick(p.desc)) + "</p>" +
          '<div class="card-foot"><span class="card-go">' + esc(pick(tools[0].name)) + icon("arrow", "flip") + "</span></div></a>";
      }).join("");
    }

    // Category cards
    var cg = $("#category-grid");
    if (cg) {
      cg.innerHTML = DATA.categories.map(function (c) {
        var n = scriptsIn(c.id).length;
        if (!n && !preview) return "";
        var inner = '<span class="card-icon">' + cardIcon(c.icon) + "</span>" +
          "<h3>" + esc(pick(c.name)) + "</h3><p>" + esc(pick(c.desc)) + "</p>" +
          '<div class="card-foot">' + (n ? '<span class="chip chip-count">' + esc(countTools(n)) + '</span><span class="card-go">' + esc(t("view_tools")) + icon("arrow", "flip") + "</span>"
                                           : '<span class="chip chip-soon">' + esc(t("soon")) + "</span>") + "</div>";
        return n ? '<a class="card" href="' + esc(catHref(c.id)) + '">' + inner + "</a>"
                 : '<div class="card is-soon" aria-disabled="true">' + inner + "</div>";
      }).join("");
    }

    // Steps
    var sg = $("#steps-grid");
    if (sg) sg.innerHTML = [1, 2, 3].map(function (i) {
      return '<div class="step"><div class="step-num" aria-hidden="true">' + i + "</div><h3>" + esc(t("step" + i + "_t")) + "</h3><p>" + esc(t("step" + i + "_d")) + "</p></div>";
    }).join("");

    // Trust
    var tg = $("#trust-grid");
    if (tg) tg.innerHTML = [["eye", "ti-ok"], ["lock", ""], ["undo", "ti-warn"]].map(function (x, k) {
      var i = k + 1;
      return '<div class="trust-item"><span class="card-icon ' + x[1] + '">' + icon(x[0]) + "</span><div><h3>" + esc(t("trust" + i + "_t")) + "</h3><p>" + esc(t("trust" + i + "_d")) + "</p></div></div>";
    }).join("");

    // Quick links
    var qg = $("#quick-grid");
    if (qg) qg.innerHTML = [["play", "how-to-run.html"], ["file", "report-viewer.html"], ["globe", "online-tools.html"]].map(function (x, k) {
      var i = k + 1;
      return '<a class="card quick" href="' + x[1] + '"><span class="card-icon">' + icon(x[0]) + '</span><span class="quick-text"><strong>' + esc(t("quick" + i + "_t")) + "</strong><span>" + esc(t("quick" + i + "_d")) + "</span></span>" + icon("arrow", "flip") + "</a>";
    }).join("");

    var s = $("#search"); if (s && s._render) s._render();
  }

  /* ---------- Language change (no reload) ---------- */
  function setLang(l) {
    if (LANGS.indexOf(l) === -1 || l === state.lang) return;
    state.lang = l;
    store("m365tk-lang", l);
    renderAll();
    var b = document.querySelector('[data-lang="' + l + '"]'); if (b) b.focus();
  }

  function renderAll() {
    applyLang();
    applyStaticTexts();
    renderHeader();
    renderFooter();
    var page = document.body.getAttribute("data-page");
    if (page === "home") renderHome();
    else if (typeof window.M365TK.renderPage === "function") window.M365TK.renderPage();
  }

  /* ---------- Start ---------- */
  function init() {
    state.lang = detectLang();
    var th = store("m365tk-theme");
    state.theme = (th === "light" || th === "dark") ? th : "auto";
    store("m365tk-lang", state.lang);
    applyTheme();
    if (window.matchMedia) {
      var mq = matchMedia("(prefers-color-scheme: dark)");
      var onChange = function () { if (state.theme === "auto") applyTheme(); };
      if (mq.addEventListener) mq.addEventListener("change", onChange); else if (mq.addListener) mq.addListener(onChange);
    }
    // Old-style links (#tool=Name) go to the tool page once it exists
    var m = /^#tool=([\w-]+)/.exec(location.hash);
    if (m && READY_PAGES.indexOf("tool.html") > -1) { location.replace(toolHref(m[1]) + "&lang=" + state.lang); return; }
    initSearch();
    renderAll();
  }

  // Shared helpers for page scripts (e.g. assets/tool.js) and for testing
  window.M365TK = {
    version: APP_VERSION, DATA: DATA, search: search, t: t, setLang: setLang,
    lang: function () { return state.lang; },
    icon: icon, cardIcon: cardIcon, esc: esc, pick: pick, toast: toast, store: store,
    scriptById: scriptById, catName: catName, catHref: catHref, toolHref: toolHref,
    scriptsIn: scriptsIn, countTools: countTools, norm: norm,
    renderPage: null   // a page script sets this; it runs on start and after every language change
  };

  // Wait until all page scripts (loaded with defer) are ready, then start
  if (document.readyState === "complete") init(); else document.addEventListener("DOMContentLoaded", init);
})();
