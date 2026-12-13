/*
 * VARGA CANTIERI — Console desktop (modulo di sola presentazione)
 * Revisione: 20261213-dc1
 *
 * Cosa fa:
 *  - su desktop (>= 1024px, puntatore fine, hover) e solo dopo l'autenticazione
 *    già gestita dall'app originale, imposta html.vdc-on: il menu originale
 *    #side-menu diventa una barra laterale persistente (solo CSS);
 *  - aggiunge un'intestazione (marchio, ricerca, Panoramica) e una barra
 *    superiore (titolo pagina, stato connessione/sincronizzazione, Aggiorna,
 *    Account) come elementi fratelli del menu, senza spostare DOM originale;
 *  - riordina visivamente le voci esistenti tramite una regola CSS generata
 *    (nessun attributo modificato sui pulsanti originali).
 *
 * Cosa NON fa:
 *  - nessuna lettura/scrittura/listener Firebase o Firestore, nessuno storage;
 *  - non ridefinisce, avvolge o intercetta funzioni dell'app;
 *  - non mostra voci nascoste, disabilitate o riservate: le voci visibili sono
 *    esattamente quelle che il menu originale rende visibili;
 *  - i clic sulle voci di menu restano clic reali dell'utente sui pulsanti
 *    originali (nessun inoltro sintetico).
 */
(function () {
  "use strict";

  var REVISION = "20261213-dc1";
  var DESKTOP_QUERY = "(min-width: 1024px) and (hover: hover) and (pointer: fine)";
  if (window.__vargaDesktopConsole) return;
  window.__vargaDesktopConsole = { revision: REVISION };

  try {
    if (window.Capacitor && typeof window.Capacitor.isNativePlatform === "function" && window.Capacitor.isNativePlatform()) return;
  } catch (_) { /* browser */ }
  if (!window.matchMedia) return;
  var mq = window.matchMedia(DESKTOP_QUERY);

  var GROUPS = [
    { key: "commesse", label: "Commesse e impianti", base: 100, items: ["#open-panel-commesse", "#open-lavori-occasionali-v2", "#open-panel-programmazione", "#open-panel-global", "#open-segnalazioni-btn", "#open-preventivi-btn"] },
    { key: "squadre", label: "Squadre", base: 200, items: ["#open-shared-squadre-view", "#open-panel-squadre"] },
    { key: "personale", label: "Personale", base: 300, items: ["#open-panel-personale", "#open-personal-services-btn"] },
    { key: "mezzi", label: "Mezzi", base: 400, items: ["#open-panel-mezzi"] },
    { key: "ore", label: "Ore e presenze", base: 500, items: ["#open-hours-btn", "#open-timbratura-reminder-btn"] },
    { key: "calendario", label: "Calendario", base: 550, items: ["#open-shared-calendar-view"] },
    { key: "neve", label: "Servizio neve", base: 600, items: ["#snow-service-btn"] },
    { key: "territorio", label: "Verde e territorio", base: 700, items: ["#open-gardening-assistant-btn", "#open-tree-search-btn", "#open-verde-bologna-btn", "#open-verde-levato-btn", "#open-green-areas-btn", "#open-urban-furniture-btn", "#open-wastewater-plants-btn", "#open-equipment-assistant-btn"] },
    { key: "comunicazione", label: "Comunicazione", base: 800, items: ["#notification-inbox-btn", "#open-panel-banner", "#open-panel-banner-gestione", "#open-panel-notifiche", "#open-panel-info-utili"] },
    { key: "documenti", label: "Documenti", base: 850, items: ["#open-private-docs-btn", "#open-private-docs-upload-btn", "#open-pos-btn", "#open-book-pdf-btn"] },
    { key: "altri", label: "Altri moduli", base: 900, items: [] },
    { key: "strumenti", label: "Strumenti e account", base: 950, items: [".navigation-preference-setting", "#open-howto-btn", "#install-app-btn", "#open-app-bug-report-btn", "#password-access-manager-btn", "#varga-account-delete-menu"] },
    { key: "admin", label: "Amministrazione", base: 1000, items: ["#open-panel-utenti", "#open-control-center-btn", "#open-update-center-btn"] }
  ];
  var KNOWN_SELECTORS = [];
  GROUPS.forEach(function (g) { KNOWN_SELECTORS = KNOWN_SELECTORS.concat(g.items); });

  /* Pagine con un proprio pulsante "indietro/chiudi" originale. */
  var PAGES = [
    { sel: "#management-page", back: "#management-close-btn" },
    { sel: "#tree-search-page", back: "#tree-search-back-btn" },
    { sel: "#green-areas-page", back: "#green-areas-back-btn" },
    { sel: "#urban-furniture-page", back: "#urban-furniture-back-btn" },
    { sel: "#wastewater-plants-page", back: "#wastewater-plants-back-btn" },
    { sel: "#snow-service-page", back: "#snow-service-back-btn" },
    { sel: "#private-docs-page", back: "#back-from-private-docs-btn" },
    { sel: "#control-center-page", back: "#back-from-control-center-btn" },
    { sel: "#map-fullscreen-page", back: null },
    { sel: ".pv-page", back: null }
  ];

  var state = {
    on: false,
    built: false,
    brand: null,
    topbar: null,
    search: null,
    searchEmpty: null,
    homeBtn: null,
    title: null,
    crumb: null,
    connChip: null,
    syncChip: null,
    accountBtn: null,
    refreshBtn: null,
    orderStyle: null,
    filterStyle: null,
    activeStyle: null,
    query: "",
    scheduled: false,
    observers: [],
    watched: new WeakSet()
  };

  function $(sel, root) { try { return (root || document).querySelector(sel); } catch (_) { return null; } }
  function $all(sel, root) { try { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); } catch (_) { return []; } }
  function isShown(el) {
    if (!el || !el.isConnected) return false;
    if (el.classList.contains("hidden") || el.hidden) return false;
    /* Considera anche gli antenati nascosti (es. dialog dentro un contenitore chiuso). */
    if (typeof el.checkVisibility === "function") {
      if (!el.checkVisibility({ visibilityProperty: true })) return false;
    } else if (!el.getClientRects().length) {
      return false;
    }
    return window.getComputedStyle(el).visibility !== "hidden";
  }
  function norm(text) {
    return String(text || "").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/\s+/g, " ").trim().toLowerCase();
  }
  function cssId(id) { return window.CSS && CSS.escape ? CSS.escape(id) : id.replace(/[^a-zA-Z0-9_-]/g, "\\$&"); }
  function el(tag, attrs, text) {
    var node = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) { node.setAttribute(k, attrs[k]); });
    if (text != null) node.textContent = text;
    return node;
  }

  /* ---------------- Stato di attivazione ---------------- */
  function authReady() {
    var body = document.body;
    if (!body) return false;
    if (body.classList.contains("auth-pending") || body.classList.contains("auth-required") || body.classList.contains("auth-banned")) return false;
    var startup = $("#app-startup-loading");
    if (startup && !startup.classList.contains("hidden")) return false;
    var approval = $("#access-approval-screen");
    if (approval && !approval.classList.contains("hidden")) return false;
    var gate = $("#auth-gate");
    if (gate && !gate.classList.contains("hidden")) return false;
    return Boolean($("#side-menu .side-menu-body"));
  }

  function evaluate() {
    var want = mq.matches && authReady();
    if (want && !state.on) activate();
    else if (!want && state.on) deactivate();
    if (state.on) refresh();
  }

  function schedule() {
    if (state.scheduled) return;
    state.scheduled = true;
    window.requestAnimationFrame(function () {
      state.scheduled = false;
      evaluate();
    });
  }

  /* ---------------- Costruzione elementi propri ---------------- */
  function build() {
    if (state.built) return;
    state.built = true;
    var sideMenu = $("#side-menu");

    var brand = el("div", { id: "vdc-brand", role: "region", "aria-label": "VARGA CANTIERI Gestionale" });
    var row = el("div", { class: "vdc-brand-row" });
    var logo = el("img", { class: "vdc-brand-logo", src: "./icons/varga-cantieri-192.png", alt: "", width: "32", height: "32", decoding: "async" });
    var text = el("div", { class: "vdc-brand-text" });
    text.appendChild(el("span", { class: "vdc-brand-name" }, "VARGA CANTIERI"));
    text.appendChild(el("span", { class: "vdc-brand-sub" }, "Gestionale"));
    row.appendChild(logo);
    row.appendChild(text);

    var searchWrap = el("div", { class: "vdc-search", role: "search" });
    var search = el("input", {
      id: "vdc-nav-search",
      type: "search",
      placeholder: "Cerca nel menu…",
      "aria-label": "Cerca tra le voci del menu",
      autocomplete: "off",
      spellcheck: "false"
    });
    searchWrap.appendChild(search);
    searchWrap.appendChild(el("kbd", { "aria-hidden": "true" }, "Ctrl K"));
    var empty = el("p", { class: "vdc-search-empty", role: "status", "aria-live": "polite" }, "");

    var home = el("button", { type: "button", class: "vdc-home-btn", id: "vdc-home-btn" });
    home.appendChild(el("span", { class: "vdc-ico", "aria-hidden": "true" }, "🏠"));
    home.appendChild(el("span", null, "Panoramica"));

    brand.appendChild(row);
    brand.appendChild(searchWrap);
    brand.appendChild(home);
    brand.appendChild(empty);

    var top = el("div", { id: "vdc-topbar", role: "toolbar", "aria-label": "Barra strumenti gestionale" });
    var crumb = el("div", { class: "vdc-crumb" });
    var crumbSmall = el("small", null, "VARGA CANTIERI");
    var title = el("h1", { class: "vdc-title", id: "vdc-page-title" }, "Panoramica");
    crumb.appendChild(crumbSmall);
    crumb.appendChild(title);
    var conn = el("span", { class: "vdc-chip", id: "vdc-conn-chip", title: "Stato connessione (dall'app)" });
    var sync = el("span", { class: "vdc-chip", id: "vdc-sync-chip", title: "Stato sincronizzazione (dall'app)" });
    var refreshBtn = el("button", { type: "button", class: "vdc-tool", id: "vdc-refresh-btn", title: "Aggiorna i dati dell'app (stessa azione del pulsante Refresh)" });
    refreshBtn.appendChild(el("span", { "aria-hidden": "true" }, "↻"));
    refreshBtn.appendChild(el("span", null, "Aggiorna"));
    var accountBtn = el("button", { type: "button", class: "vdc-tool", id: "vdc-account-btn", title: "Dati utente (stessa azione del pulsante Login/utente)" });
    accountBtn.appendChild(el("span", { "aria-hidden": "true" }, "👤"));
    accountBtn.appendChild(el("span", null, "Account"));
    top.appendChild(crumb);
    top.appendChild(conn);
    top.appendChild(sync);
    top.appendChild(refreshBtn);
    top.appendChild(accountBtn);

    /* Fratelli del menu originale: ordine DOM = intestazione, menu, barra superiore. */
    sideMenu.parentNode.insertBefore(brand, sideMenu);
    sideMenu.parentNode.insertBefore(top, sideMenu.nextSibling);

    state.brand = brand;
    state.topbar = top;
    state.search = search;
    state.searchEmpty = empty;
    state.homeBtn = home;
    state.title = title;
    state.crumb = crumbSmall;
    state.connChip = conn;
    state.syncChip = sync;
    state.refreshBtn = refreshBtn;
    state.accountBtn = accountBtn;

    state.orderStyle = el("style", { id: "vdc-order-style" });
    state.filterStyle = el("style", { id: "vdc-filter-style" });
    state.activeStyle = el("style", { id: "vdc-active-style" });
    document.head.appendChild(state.orderStyle);
    document.head.appendChild(state.filterStyle);
    document.head.appendChild(state.activeStyle);
    state.orderStyle.textContent = buildOrderCss();

    search.addEventListener("input", function () { state.query = search.value; applyFilter(); });
    search.addEventListener("keydown", onSearchKey);
    home.addEventListener("click", goHome);
    refreshBtn.addEventListener("click", function () {
      var original = $("#refresh-app-btn");
      if (original && !original.disabled) original.click();
    });
    accountBtn.addEventListener("click", openAccount);
    brand.addEventListener("keydown", onNavKey);
  }

  function buildOrderCss() {
    var rules = [];
    var scope = "html.vdc-on body #side-menu ";
    GROUPS.forEach(function (g) {
      rules.push(scope + ".vdc-group-label[data-vdc-group=\"" + g.key + "\"]{order:" + (g.base - 1) + "}");
      g.items.forEach(function (sel, i) {
        rules.push(scope + ".side-menu-body " + sel + "{order:" + (g.base + 1 + i) + "}");
      });
    });
    return rules.join("\n");
  }

  function ensureLabels() {
    var body = $("#side-menu .side-menu-body");
    if (!body) return;
    GROUPS.forEach(function (g) {
      var label = body.querySelector(":scope > .vdc-group-label[data-vdc-group=\"" + g.key + "\"]");
      if (!label) {
        label = el("div", { class: "vdc-group-label", "data-vdc-group": g.key, "aria-hidden": "true" }, g.label);
        body.appendChild(label);
      }
    });
  }

  function removeLabels() {
    $all("#side-menu .vdc-group-label").forEach(function (n) { n.remove(); });
  }

  /* Voci originali presenti nel menu (pulsanti + impostazione navigatore). */
  function menuItems() {
    var body = $("#side-menu .side-menu-body");
    if (!body) return [];
    return $all(".menu-title-btn, .navigation-preference-setting", body).filter(function (n) {
      return !n.classList.contains("vdc-group-label") && n.closest("#side-menu .side-menu-body") === body;
    });
  }

  function groupOf(node) {
    for (var i = 0; i < GROUPS.length; i += 1) {
      for (var j = 0; j < GROUPS[i].items.length; j += 1) {
        try { if (node.matches(GROUPS[i].items[j])) return GROUPS[i].key; } catch (_) {}
      }
    }
    return "altri";
  }

  function updateLabels() {
    var visibleByGroup = {};
    var any = false;
    menuItems().forEach(function (node) {
      if (!isShown(node)) return;
      visibleByGroup[groupOf(node)] = true;
      any = true;
    });
    $all("#side-menu .vdc-group-label").forEach(function (label) {
      label.classList.toggle("vdc-empty", !visibleByGroup[label.getAttribute("data-vdc-group")]);
    });
    if (state.searchEmpty) {
      state.searchEmpty.textContent = state.query && !any ? "Nessuna voce corrisponde alla ricerca." : "";
    }
  }

  /* ---------------- Ricerca ---------------- */
  function itemText(node) {
    var label = node.querySelector && node.querySelector("label");
    return norm((label ? label.textContent : node.textContent) + " " + (node.getAttribute("aria-label") || ""));
  }

  function applyFilter() {
    var q = norm(state.query);
    var rules = [];
    if (q) {
      menuItems().forEach(function (node) {
        if (itemText(node).indexOf(q) !== -1) return;
        if (node.id) rules.push("html.vdc-on body #side-menu #" + cssId(node.id) + "{display:none!important}");
        else if (node.classList.contains("navigation-preference-setting")) rules.push("html.vdc-on body #side-menu .navigation-preference-setting{display:none!important}");
      });
    }
    state.filterStyle.textContent = rules.join("\n");
    updateLabels();
  }

  function visualItems() {
    return menuItems().filter(isShown).map(function (node) {
      var focusTarget = node.matches("button") ? node : node.querySelector("select, button, input");
      return { node: node, target: focusTarget, top: node.getBoundingClientRect().top };
    }).filter(function (x) { return x.target && !x.target.disabled; })
      .sort(function (a, b) { return a.top - b.top; })
      .map(function (x) { return x.target; });
  }

  function onSearchKey(event) {
    if (event.key === "ArrowDown" || event.key === "Enter") {
      var first = visualItems()[0];
      if (first) {
        event.preventDefault();
        first.focus();
        first.scrollIntoView({ block: "nearest" });
      }
    } else if (event.key === "Escape") {
      if (state.search.value) {
        event.preventDefault();
        state.search.value = "";
        state.query = "";
        applyFilter();
      }
    }
  }

  /* Ordine di tabulazione coerente con l'ordine visivo della barra laterale. */
  function navSequence() {
    return [state.search, state.homeBtn].concat(visualItems());
  }

  function onNavKey(event) {
    if (!state.on) return;
    var key = event.key;
    if (key !== "Tab" && key !== "ArrowDown" && key !== "ArrowUp") return;
    var active = document.activeElement;
    /* Le frecce nel campo di ricerca sono gestite da onSearchKey. */
    if (key !== "Tab" && (event.target === state.search || active === state.search)) return;
    var seq = navSequence();
    var idx = seq.indexOf(active);
    if (idx === -1) return;
    var forward = key === "ArrowDown" || (key === "Tab" && !event.shiftKey);
    var next = seq[idx + (forward ? 1 : -1)];
    if (!next && key === "Tab" && forward) next = state.topbar.querySelector("button:not([hidden])");
    if (!next) return;
    event.preventDefault();
    next.focus();
    if (next.scrollIntoView) next.scrollIntoView({ block: "nearest" });
  }

  function onGlobalKey(event) {
    if (!state.on) return;
    var target = event.target;
    var typing = target && (target.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(target.tagName));
    var isShortcut = (event.key === "k" || event.key === "K") && (event.ctrlKey || event.metaKey) && !event.altKey;
    var isSlash = event.key === "/" && !typing && !event.ctrlKey && !event.metaKey && !event.altKey;
    if (!isShortcut && !isSlash) return;
    if (modalOpen()) return;
    event.preventDefault();
    state.search.focus();
    state.search.select();
  }

  function modalOpen() {
    return $all("[aria-modal=\"true\"]").some(isShown);
  }

  /* ---------------- Navigazione ---------------- */
  function visiblePage() {
    for (var i = 0; i < PAGES.length; i += 1) {
      var page = $(PAGES[i].sel);
      if (page && isShown(page)) return { page: page, def: PAGES[i] };
    }
    var main = $("main.container");
    if (main) {
      var sections = $all(":scope > section[id]", main).filter(function (s) { return s.id !== "home-page" && isShown(s); });
      if (sections.length) return { page: sections[0], def: null };
    }
    return null;
  }

  function goHome() {
    var current = visiblePage();
    if (current && current.def && current.def.back) {
      var back = $(current.def.back);
      if (back && !back.disabled) {
        back.click();
        state.activeStyle.textContent = "";
        schedule();
        return;
      }
    }
    if (window.location.hash && window.location.hash !== "#") {
      window.location.hash = "";
    }
    state.activeStyle.textContent = "";
    var homePage = $("#home-page");
    if (homePage && isShown(homePage)) window.scrollTo({ top: 0, behavior: "auto" });
    schedule();
  }

  function openAccount() {
    var toggle = $("#user-toggle-btn");
    if (!toggle) return;
    var homePage = $("#home-page");
    var open = function () {
      if (toggle.getAttribute("aria-expanded") !== "true") toggle.click();
      var card = $("#user-card");
      if (card && card.scrollIntoView) card.scrollIntoView({ block: "start", behavior: "auto" });
    };
    if (homePage && isShown(homePage) && !visiblePage()) { open(); return; }
    goHome();
    window.setTimeout(function () {
      if (homePage && isShown(homePage)) open();
    }, 120);
  }

  function onMenuClick(event) {
    if (!state.on) return;
    var button = event.target && event.target.closest ? event.target.closest("#side-menu .menu-title-btn") : null;
    if (!button || !button.id) return;
    state.activeStyle.textContent =
      "html.vdc-on body #side-menu #" + cssId(button.id) + "{background:rgba(34,163,145,.18)!important;color:#fff!important;box-shadow:inset 3px 0 0 #22a391!important}";
    window.setTimeout(schedule, 250);
  }

  /* ---------------- Aggiornamento barra superiore ---------------- */
  function pageTitle() {
    var current = visiblePage();
    if (!current) {
      var homePage = $("#home-page");
      return homePage && isShown(homePage) ? "Panoramica" : "";
    }
    if (current.page.id === "management-page") {
      var mt = $("#management-title");
      if (mt && mt.textContent.trim()) return mt.textContent.trim();
    }
    var heading = $all("h1, h2", current.page).filter(isShown)[0];
    return heading ? heading.textContent.replace(/\s+/g, " ").trim().slice(0, 80) : "";
  }

  function refresh() {
    ensureLabels();
    watchDynamic();
    var menu = $("#side-menu");
    if (menu && menu.getAttribute("aria-hidden") !== "false") menu.setAttribute("aria-hidden", "false");
    if (state.query) applyFilter(); else updateLabels();

    var title = pageTitle();
    var isHome = title === "Panoramica";
    state.title.textContent = title || "Gestionale";
    if (isHome) state.homeBtn.setAttribute("aria-current", "page");
    else state.homeBtn.removeAttribute("aria-current");

    var conn = $("#connection-indicator");
    var offline = $("#offline-mode-indicator");
    var connText = offline && isShownLoose(offline) ? offline.textContent : (conn ? conn.textContent : "");
    state.connChip.textContent = String(connText || "").replace(/\s+/g, " ").trim();
    var badge = $("#" + SYNC_BADGE_ID);
    state.syncChip.textContent = badge ? String(badge.textContent || "").replace(/\s+/g, " ").trim() : "";

    var refreshOriginal = $("#refresh-app-btn");
    state.refreshBtn.hidden = !refreshOriginal;
    state.refreshBtn.disabled = Boolean(refreshOriginal && refreshOriginal.disabled);
    var toggle = $("#user-toggle-btn");
    state.accountBtn.hidden = !toggle || toggle.classList.contains("hidden");
  }

  /* Elementi che possono stare in pagine nascoste: controllo solo la classe. */
  function isShownLoose(node) { return node && !node.classList.contains("hidden") && !node.hidden; }

  var SYNC_BADGE_ID = "hera-data-sync-status";

  function observe(target, options) {
    if (!target || state.watched.has(target)) return;
    state.watched.add(target);
    var obs = new MutationObserver(schedule);
    obs.observe(target, options);
    state.observers.push(obs);
  }

  function watchDynamic() {
    observe($("#connection-indicator"), { childList: true, characterData: true, subtree: true });
    observe($("#offline-mode-indicator"), { attributes: true, attributeFilter: ["class"] });
    observe($("#" + SYNC_BADGE_ID), { childList: true, characterData: true, subtree: true });
    observe($("#management-title"), { childList: true, characterData: true, subtree: true });
    observe($("#refresh-app-btn"), { attributes: true, attributeFilter: ["disabled", "class"] });
    PAGES.forEach(function (p) { observe($(p.sel), { attributes: true, attributeFilter: ["class", "hidden"] }); });
    var main = $("main.container");
    if (main) $all(":scope > section[id]", main).forEach(function (s) { observe(s, { attributes: true, attributeFilter: ["class", "hidden"] }); });
  }

  function activate() {
    build();
    state.on = true;
    document.documentElement.classList.add("vdc-on");
    ensureLabels();
    applyFilter();
  }

  function deactivate() {
    state.on = false;
    document.documentElement.classList.remove("vdc-on");
    removeLabels();
    if (state.filterStyle) state.filterStyle.textContent = "";
    if (state.activeStyle) state.activeStyle.textContent = "";
    var menu = $("#side-menu");
    if (menu && menu.classList.contains("hidden")) menu.setAttribute("aria-hidden", "true");
  }

  function start() {
    var body = document.body;
    var sideMenu = $("#side-menu");
    if (!body || !sideMenu) return;
    observe(body, { attributes: true, attributeFilter: ["class"] });
    observe($("#app-startup-loading"), { attributes: true, attributeFilter: ["class"] });
    observe($("#access-approval-screen"), { attributes: true, attributeFilter: ["class"] });
    observe($("#auth-gate"), { attributes: true, attributeFilter: ["class"] });
    /* Il menu originale cambia voci in base a ruolo/modalità: rileggo solo il DOM. */
    var menuObs = new MutationObserver(function (records) {
      for (var i = 0; i < records.length; i += 1) {
        var t = records[i].target;
        if (t && t.classList && t.classList.contains("vdc-group-label")) continue;
        schedule();
        return;
      }
    });
    menuObs.observe(sideMenu, { childList: true, subtree: true, attributes: true, attributeFilter: ["class", "hidden", "style", "disabled", "aria-hidden"] });
    state.observers.push(menuObs);

    if (mq.addEventListener) mq.addEventListener("change", schedule);
    else if (mq.addListener) mq.addListener(schedule);
    window.addEventListener("hashchange", schedule);
    window.addEventListener("popstate", schedule);
    window.addEventListener("online", schedule);
    window.addEventListener("offline", schedule);
    document.addEventListener("keydown", onGlobalKey);
    sideMenu.addEventListener("keydown", onNavKey);
    sideMenu.addEventListener("click", onMenuClick, { passive: true });
    document.addEventListener("click", function () { if (state.on) window.setTimeout(schedule, 200); }, { passive: true });
    evaluate();
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start, { once: true });
  else start();
})();
