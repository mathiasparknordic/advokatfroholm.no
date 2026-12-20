/*!
 * Timeføring – Advokat Geir Frøholm AS
 * © 2026 Mathias Frøholm. Alle rettigheter forbeholdt.
 * Kopiering, endring eller gjenbruk uten skriftlig tillatelse er ikke tillatt.
 */
/*
 * Timeføring – brukergrensesnitt.
 * Avhenger av: TIMER_CONFIG, Auth, Graph, Store, Brreg, Oppdrag (parser.js), Faktura (excel.js).
 * Ingen inline-skript, ingen alert/confirm/prompt.
 */
(function () {
  "use strict";

  var CFG = window.TIMER_CONFIG || {};
  var rot = document.getElementById("app");

  // =====================================================================
  // Hjelpere: DOM
  // =====================================================================
  function el(tag, attrs) {
    var n = document.createElement(tag);
    if (attrs) {
      Object.keys(attrs).forEach(function (k) {
        var v = attrs[k];
        if (v === null || v === undefined || v === false) return;
        if (k === "class") n.className = v;
        else if (k === "text") n.textContent = v;
        else if (k === "html") n.innerHTML = v; // kun statisk markup (ikoner)
        else if (k.slice(0, 2) === "on" && typeof v === "function") n.addEventListener(k.slice(2), v);
        else if (k === "value" || k === "checked" || k === "disabled" || k === "selected") n[k] = v;
        else if (k === "dataset") Object.keys(v).forEach(function (d) { n.dataset[d] = v[d]; });
        else n.setAttribute(k, v === true ? "" : v);
      });
    }
    for (var i = 2; i < arguments.length; i++) leggTil(n, arguments[i]);
    return n;
  }
  function leggTil(n, c) {
    if (c === null || c === undefined || c === false) return;
    if (Array.isArray(c)) { c.forEach(function (x) { leggTil(n, x); }); return; }
    n.appendChild(c.nodeType ? c : document.createTextNode(String(c)));
  }
  function tom(n) { while (n.firstChild) n.removeChild(n.firstChild); return n; }
  function erstatt(n) { tom(n); for (var i = 1; i < arguments.length; i++) leggTil(n, arguments[i]); return n; }

  var unik = 0;
  function uid(p) { unik++; return (p || "f") + "-" + unik; }

  // =====================================================================
  // Ikoner (statisk SVG)
  // =====================================================================
  var IKON = {
    oversikt: '<rect x="4" y="4" width="7" height="7"/><rect x="13" y="4" width="7" height="4"/><rect x="13" y="10" width="7" height="10"/><rect x="4" y="13" width="7" height="7"/>',
    timer: '<circle cx="12" cy="12" r="8"/><path d="M12 7.5V12l3 2"/>',
    saker: '<path d="M3 6h6l2 2h10v11H3z"/>',
    oppdrag: '<path d="M6 3h8l4 4v14H6z"/><path d="M14 3v4h4"/><path d="M12 11v6M9 14h6"/>',
    faktura: '<rect x="4" y="4" width="16" height="16"/><path d="M4 10h16M10 10v10"/>',
    innst: '<path d="M4 7h9M17 7h3M4 17h3M11 17h9"/><rect x="13" y="5" width="4" height="4"/><rect x="7" y="15" width="4" height="4"/>',
    pluss: '<path d="M12 5v14M5 12h14"/>',
    kamera: '<path d="M4 8h3.5l1.5-2h6l1.5 2H20v11H4z"/><circle cx="12" cy="13.5" r="3.5"/>',
    binders: '<path d="M8 12.5l5.5-5.5a2.8 2.8 0 0 1 4 4L10 18.5a4.2 4.2 0 0 1-6-6L11 5.5"/>',
    mer: '<path d="M5 12h.01M12 12h.01M19 12h.01" stroke-width="3"/>',
    rapport: '<path d="M4 20h16"/><path d="M7 16v-5M12 16V6M17 16v-8"/>',
    ut: '<path d="M14 4h5v16h-5"/><path d="M10 8l-4 4 4 4M6 12h10"/>',
    las: '<rect x="5" y="11" width="14" height="9"/><path d="M8 11V8a4 4 0 0 1 8 0v3"/>',
    last: '<path d="M12 4v11M7 10l5 5 5-5M5 20h14"/>',
    send: '<path d="M4 12l16-8-6 16-2-6z"/>',
    sok: '<circle cx="11" cy="11" r="6"/><path d="M20 20l-4.5-4.5"/>',
    lukk: '<path d="M6 6l12 12M18 6L6 18"/>',
    klokke: '<circle cx="12" cy="13" r="7"/><path d="M12 9.5V13M10 3h4"/>',
    advarsel: '<path d="M12 4l9 16H3z"/><path d="M12 10v4M12 17h.01"/>',
    rediger: '<path d="M4 20h4L19 9l-4-4L4 16z"/>'
  };
  function ikon(navn, klasse) {
    return el("span", { class: "ikon" + (klasse ? " " + klasse : ""), "aria-hidden": "true",
      html: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="square" stroke-linejoin="miter">' + (IKON[navn] || "") + "</svg>" });
  }

  // =====================================================================
  // Hjelpere: format
  // =====================================================================
  var nf0 = new Intl.NumberFormat("nb-NO", { maximumFractionDigits: 0 });
  var nf2 = new Intl.NumberFormat("nb-NO", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  var nfT = new Intl.NumberFormat("nb-NO", { maximumFractionDigits: 2 });
  function kr(n) {
    n = Number(n) || 0;
    var hel = Math.abs(n - Math.round(n)) < 0.005;
    return "kr " + (hel ? nf0.format(Math.round(n)) : nf2.format(n));
  }
  function krHel(n) { return "kr " + nf0.format(Math.round(Number(n) || 0)); }
  function t(n) { return nfT.format(Number(n) || 0) + " t"; }
  function tTall(n) { return nfT.format(Number(n) || 0); }
  function dato(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || "");
    if (!m) return "";
    if (iso.length > 10) { var d = new Date(iso); return pad(d.getDate()) + "." + pad(d.getMonth() + 1) + "." + d.getFullYear(); }
    return m[3] + "." + m[2] + "." + m[1];
  }
  function klokkeslett(iso) { var d = new Date(iso); return pad(d.getHours()) + ":" + pad(d.getMinutes()); }
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function isoTilDate(iso) { var p = String(iso).slice(0, 10).split("-").map(Number); return new Date(p[0], p[1] - 1, p[2]); }
  function dagerMellom(fra, til) { return Math.round((isoTilDate(til) - isoTilDate(fra)) / 864e5); }
  var UKEDAG = ["søndag", "mandag", "tirsdag", "onsdag", "torsdag", "fredag", "lørdag"];
  var MND = ["jan.", "feb.", "mars", "april", "mai", "juni", "juli", "aug.", "sep.", "okt.", "nov.", "des."];
  function datoLang(iso) {
    var d = isoTilDate(iso);
    var diff = dagerMellom(iso, Store.idag());
    var basis = d.getDate() + ". " + MND[d.getMonth()];
    if (diff === 0) return "I dag, " + basis;
    if (diff === 1) return "I går, " + basis;
    return UKEDAG[d.getDay()].charAt(0).toUpperCase() + UKEDAG[d.getDay()].slice(1) + " " + basis;
  }
  function nedtelling(iso) {
    var n = dagerMellom(Store.idag(), iso);
    if (n === 0) return "i dag";
    if (n === 1) return "i morgen";
    if (n > 1) return "om " + n + " dager";
    if (n === -1) return "skulle gått i går";
    return "skulle gått for " + (-n) + " dager siden";
  }

  /** Tolker timer: «1,5», «1.5», «1:30», «90m», «1t 30m», «2 t». Returnerer tall eller NaN. */
  function tolkTimer(s) {
    s = String(s || "").trim().toLowerCase().replace(/\s+/g, " ");
    if (!s) return NaN;
    var m;
    if ((m = /^(\d{1,2}):(\d{1,2})$/.exec(s))) { var min = +m[2]; return min < 60 ? +m[1] + min / 60 : NaN; }
    if ((m = /^(\d+)\s*m(in)?$/.exec(s))) return +m[1] / 60;
    if ((m = /^(\d+(?:[.,]\d+)?)\s*t(imer?)?\s*(?:(\d+)\s*m(in)?)?$/.exec(s))) return parseFloat(m[1].replace(",", ".")) + (m[3] ? +m[3] / 60 : 0);
    if (/^\d+(?:[.,]\d+)?$/.test(s)) return parseFloat(s.replace(",", "."));
    return NaN;
  }
  function tolkBelop(s) {
    s = String(s || "").replace(/kr/i, "").replace(/[\s ]/g, "").replace(",", ".");
    return /^\d+(\.\d+)?$/.test(s) ? parseFloat(s) : NaN;
  }

  function erDemo() { return Store.modus() === "demo"; }

  var FIRMA = { navn: "Advokat Geir Frøholm AS", orgnr: "929 196 325" };
  // VERSJON vises i menyen og må økes sammen med ?v= i index.html ved hver publisering, så nettleseren henter nye filer.
  var VERSJON = "2026-12-20.2";
  var OPPHAV = "© 2026 Mathias Frøholm · Alle rettigheter forbeholdt";
  function prisGrenser() {
    var O = window.Oppdrag || {};
    return { min: Number(O.TIMEPRIS_MIN) || 2500, max: Number(O.TIMEPRIS_MAX) || 3000 };
  }
  function prisUvanlig(p) { var g = prisGrenser(); return isFinite(p) && p > 0 && (p < g.min || p > g.max); }
  function prisVarselTekst() { var g = prisGrenser(); return "Timeprisen ser uvanlig ut – vanlige satser er " + krHel(g.min) + "–" + nf0.format(g.max) + " eks. mva."; }
  function sendeTidTekst(iso) { var d = isoTilDate(iso); return UKEDAG[d.getDay()] + " " + dato(iso) + " kl. 07:00"; }

  function feilTekst(e) {
    if (!e) return "Noe gikk galt.";
    if (e.name === "Valideringsfeil" || e.name === "BrregFeil") return e.message;
    if (e.name === "GraphFeil") {
      if (e.status === 0) return e.message;
      if (e.status === 401 || e.status === 403) return "Mangler tilgang i Microsoft 365 (" + e.status + "). Logg inn på nytt.";
      if (e.status === 507) return "OneDrive er full.";
      return "Microsoft 365 svarte med feil " + e.status + ". " + (e.message || "");
    }
    return e.message || String(e);
  }

  function kundeNavn(id) { var k = Store.kunde(id); return k ? k.navn : "(ukjent kunde)"; }
  function sakEtikett(s) { return s ? s.saksnr + " " + s.navn : "(ukjent sak)"; }

  // =====================================================================
  // Varsler (toast) og dialoger
  // =====================================================================
  var toastOmr;
  function toast(tekst, type, valg) {
    if (!toastOmr) return;
    valg = valg || {};
    var n = el("div", { class: "toast toast-" + (type || "info"), role: type === "feil" ? "alert" : "status" }, el("span", null, tekst));
    function bort() { n.classList.add("ut"); setTimeout(function () { n.remove(); }, 300); }
    if (valg.handling) {
      n.classList.add("toast-handling");
      n.appendChild(el("button", { type: "button", class: "toast-knapp", onclick: function () { bort(); valg.handling.fn(); } }, valg.handling.tekst));
    }
    toastOmr.appendChild(n);
    setTimeout(bort, valg.varighet || (type === "feil" ? 9000 : 6000));
  }

  /** Åpner en modal dialog. Returnerer { dialog, lukk }. */
  function aapneDialog(opts) {
    var tittelId = uid("dlg");
    var d = el("dialog", { class: "dialog" + (opts.klasse ? " " + opts.klasse : ""), "aria-labelledby": tittelId });
    var lukkKnapp = el("button", { type: "button", class: "ikonknapp dialog-lukk", "aria-label": "Lukk", onclick: function () { lukk(); } }, ikon("lukk"));
    var hode = el("div", { class: "dialog-hode" }, el("h2", { id: tittelId }, opts.tittel), lukkKnapp);
    var kropp = el("div", { class: "dialog-kropp" }, opts.innhold);
    d.appendChild(hode);
    d.appendChild(kropp);
    if (opts.fot) d.appendChild(el("div", { class: "dialog-fot" }, opts.fot));
    document.body.appendChild(d);
    var lukket = false;
    function lukk(verdi) {
      if (lukket) return;
      lukket = true;
      if (d.open) d.close();
      d.remove();
      if (opts.vedLukk) opts.vedLukk(verdi);
    }
    d.addEventListener("cancel", function (e) { e.preventDefault(); lukk(); });
    // Lukk bare når både trykk og slipp skjer på selve bakgrunnen (ikke når et valg i en liste lukker lista under pekeren).
    var nedPaaBakgrunn = false;
    d.addEventListener("mousedown", function (e) { nedPaaBakgrunn = e.target === d; });
    d.addEventListener("click", function (e) { if (e.target === d && nedPaaBakgrunn) lukk(); nedPaaBakgrunn = false; });
    d.showModal();
    var forste = opts.fokus ? d.querySelector(opts.fokus) : null;
    if (forste) forste.focus();
    return { dialog: d, lukk: lukk };
  }

  /** Bekreftelsesdialog. Promise<boolean>. */
  function bekreft(o) {
    return new Promise(function (ok) {
      var svar = false;
      var okKnapp = el("button", { type: "button", class: "knapp" + (o.farlig ? " fare" : ""), onclick: function () { svar = true; h.lukk(); } }, o.ok || "OK");
      var avbryt = el("button", { type: "button", class: "knapp sekundaer", onclick: function () { h.lukk(); } }, o.avbryt || "Avbryt");
      var h = aapneDialog({
        tittel: o.tittel, klasse: "smal",
        innhold: typeof o.tekst === "string" ? el("p", null, o.tekst) : o.tekst,
        fot: [avbryt, okKnapp],
        vedLukk: function () { ok(svar); }
      });
      okKnapp.focus();
    });
  }

  // =====================================================================
  // Skjemafelt
  // =====================================================================
  function felt(o) {
    var id = o.id || uid("f");
    var input;
    if (o.type === "textarea") {
      input = el("textarea", { id: id, name: o.navn, rows: o.rader || 3, placeholder: o.placeholder, required: o.paakrevd, disabled: o.disabled });
      input.value = o.verdi == null ? "" : o.verdi;
    } else if (o.type === "select") {
      input = el("select", { id: id, name: o.navn, required: o.paakrevd, disabled: o.disabled },
        (o.valg || []).map(function (v) { return el("option", { value: v.verdi, selected: String(v.verdi) === String(o.verdi) }, v.tekst); }));
    } else {
      input = el("input", {
        id: id, name: o.navn, type: o.type || "text", value: o.verdi == null ? "" : String(o.verdi),
        inputmode: o.inputmode, autocomplete: o.autocomplete || "off", placeholder: o.placeholder,
        required: o.paakrevd, min: o.min, max: o.max, step: o.step, readonly: o.readonly, disabled: o.disabled,
        spellcheck: o.spellcheck === undefined ? null : String(o.spellcheck), enterkeyhint: o.enterkeyhint
      });
    }
    var hintId = o.hint ? uid("h") : null;
    var feilId = uid("e");
    if (hintId) input.setAttribute("aria-describedby", hintId + " " + feilId);
    else input.setAttribute("aria-describedby", feilId);
    var feilEl = el("p", { class: "felt-feil", id: feilId, "aria-live": "polite" });
    var wrap = el("div", { class: "felt" + (o.klasse ? " " + o.klasse : "") },
      el("label", { for: id }, o.etikett, o.paakrevd ? el("span", { class: "paakrevd", "aria-hidden": "true" }, " *") : null),
      o.foran ? el("div", { class: "felt-rad" }, input, o.foran) : input,
      o.hint ? el("p", { class: "felt-hint", id: hintId }, o.hint) : null,
      feilEl);
    wrap.input = input;
    wrap.settFeil = function (tekst) {
      feilEl.textContent = tekst || "";
      if (tekst) input.setAttribute("aria-invalid", "true"); else input.removeAttribute("aria-invalid");
    };
    return wrap;
  }

  function bryter(o) {
    var id = o.id || uid("b");
    var input = el("input", { type: "checkbox", id: id, class: "bryter-input", checked: !!o.verdi, role: "switch" });
    var w = el("div", { class: "bryter" + (o.klasse ? " " + o.klasse : "") }, input,
      el("label", { for: id }, el("span", { class: "bryter-spor", "aria-hidden": "true" }), el("span", null, o.etikett)));
    w.input = input;
    return w;
  }

  function chip(tekst, type, tittel) {
    return el("span", { class: "chip chip-" + (type || "noytral"), title: tittel || null }, tekst);
  }
  function statusChip(linje) {
    var s = Store.linjeStatus(linje);
    if (s.type === "sendt") return chip("Sendt " + dato(s.dato), "sendt");
    if (s.type === "ikke") return chip("Ikke fakturerbar", "noytral");
    return chip("Ufakturert", "ufakturert");
  }

  function etikett(tekst, tag) { return el(tag || "p", { class: "etikett" }, tekst); }

  // =====================================================================
  // Sak-velger (combobox med søk)
  // =====================================================================
  function sakVelger(o) {
    var id = o.id || uid("sak");
    var listeId = id + "-liste";
    var valgt = o.verdi || "";
    var aktivIndeks = -1;
    var treff = [];
    var input = el("input", {
      id: id, type: "text", role: "combobox", "aria-autocomplete": "list", "aria-expanded": "false",
      "aria-controls": listeId, autocomplete: "off", spellcheck: "false",
      placeholder: "Søk på saksnr., klient eller sak"
    });
    var liste = el("ul", { id: listeId, role: "listbox", class: "kombo-liste", hidden: true });
    var feilEl = el("p", { class: "felt-feil", "aria-live": "polite" });
    // Viser klienten for valgt sak i klartekst, så det er tydelig hvem det føres på.
    var valgtEl = el("p", { class: "kombo-valgt", "aria-live": "polite" });
    var wrap = el("div", { class: "felt kombo" + (o.klasse ? " " + o.klasse : "") },
      el("label", { for: id }, o.etikett || "Sak"), el("div", { class: "kombo-boks" }, ikon("sok", "kombo-ikon"), input, liste), valgtEl, feilEl);

    function kandidater() {
      return Store.data().saker.filter(function (s) { return s.id !== o.utelat && (s.status !== "avsluttet" || s.id === valgt); })
        .sort(function (a, b) { return String(b.opprettet).localeCompare(String(a.opprettet)); });
    }
    function tekstFor(s) { return s.saksnr + " · " + kundeNavn(s.kundeId) + " – " + s.navn; }
    function visKlient() {
      var s = Store.sak(valgt);
      tom(valgtEl);
      if (s) leggTil(valgtEl, ["Føres på klient: ", el("strong", null, kundeNavn(s.kundeId))]);
      valgtEl.hidden = !s;
    }
    function visValgt() {
      var s = Store.sak(valgt);
      input.value = s ? tekstFor(s) : "";
      visKlient();
    }
    function apne() {
      var q = input.value.trim().toLowerCase();
      var s = Store.sak(valgt);
      if (s && input.value === tekstFor(s)) q = "";
      function kundenr(kid) { var k = Store.kunde(kid); return k ? String(k.kundenr) : ""; }
      treff = kandidater().filter(function (x) {
        if (!q) return true;
        return (x.saksnr + " " + x.navn + " " + kundeNavn(x.kundeId) + " " + kundenr(x.kundeId)).toLowerCase().indexOf(q) >= 0;
      }).slice(0, 60);
      // Klienter uten aktiv sak kan ikke føres på før de har en sak. Vis dem likevel, med snarvei til å opprette saken.
      var harSak = {};
      Store.data().saker.forEach(function (x) { if (x.status !== "avsluttet") harSak[x.kundeId] = true; });
      var utenSak = Store.data().kunder.filter(function (k) {
        if (harSak[k.id]) return false;
        return !q || (k.navn + " " + k.kundenr + " " + (k.orgnr || "")).toLowerCase().indexOf(q) >= 0;
      }).sort(function (a, b) { return String(a.navn).localeCompare(String(b.navn), "nb"); });
      tom(liste);
      if (!treff.length && !utenSak.length) {
        liste.appendChild(el("li", { class: "kombo-tom", role: "presentation" }, q ? "Ingen saker eller klienter passer søket." : "Ingen aktive saker ennå."));
      }
      treff.forEach(function (x, i) {
        var li = el("li", { role: "option", id: listeId + "-" + i, "aria-selected": x.id === valgt ? "true" : "false", class: "kombo-valg" },
          el("span", { class: "kombo-nr" }, x.saksnr),
          el("span", { class: "kombo-tekst" }, el("strong", null, x.navn), el("small", null, kundeNavn(x.kundeId) + " (kundenr. " + kundenr(x.kundeId) + ") · " + krHel(x.timepris) + "/t")));
        li.addEventListener("mousedown", function (e) { e.preventDefault(); velg(x.id); });
        li.addEventListener("click", function () { velg(x.id); });
        liste.appendChild(li);
      });
      utenSak.forEach(function (k) {
        var li = el("li", { role: "presentation", class: "kombo-valg kombo-uten-sak" },
          el("span", { class: "kombo-nr" }, String(k.kundenr)),
          el("span", { class: "kombo-tekst" }, el("strong", null, k.navn), el("small", null, "Ingen sak ennå. Trykk for å opprette sak på klienten.")));
        function ny(e) {
          if (e) e.preventDefault();
          lukk();
          sakDialog(null, k.id, function (sak) { velg(sak.id); });
        }
        li.addEventListener("mousedown", ny);
        liste.appendChild(li);
      });
      aktivIndeks = treff.findIndex(function (x) { return x.id === valgt; });
      // Mens man søker er øverste treff markert, så Enter velger det man ser øverst.
      if (aktivIndeks < 0 && q && treff.length) aktivIndeks = 0;
      markerAktiv();
      liste.hidden = false;
      input.setAttribute("aria-expanded", "true");
    }
    function lukk() {
      liste.hidden = true;
      input.setAttribute("aria-expanded", "false");
      input.removeAttribute("aria-activedescendant");
    }
    function markerAktiv() {
      Array.prototype.forEach.call(liste.querySelectorAll("[role=option]"), function (li, i) {
        li.classList.toggle("aktiv", i === aktivIndeks);
        if (i === aktivIndeks) { input.setAttribute("aria-activedescendant", li.id); li.scrollIntoView({ block: "nearest" }); }
      });
    }
    function velg(sid) {
      valgt = sid;
      visValgt();
      lukk();
      wrap.settFeil("");
      if (o.vedEndring) o.vedEndring(sid);
    }
    input.addEventListener("focus", function () { input.select(); apne(); });
    // Skriver man noe nytt i feltet, gjelder ikke den gamle saken lenger. Den skal aldri komme stille tilbake.
    input.addEventListener("input", function () {
      var s = Store.sak(valgt);
      if (s && input.value !== tekstFor(s)) { valgt = ""; visKlient(); if (o.vedEndring) o.vedEndring(""); }
      wrap.settFeil("");
      apne();
    });
    input.addEventListener("blur", function () {
      setTimeout(function () {
        lukk();
        if (valgt) { visValgt(); return; }
        if (!input.value.trim()) return;
        if (treff.length === 1) velg(treff[0].id);          // entydig søk: velg treffet
        else wrap.settFeil(treff.length ? "Velg en sak fra lista." : "Ingen saker passer søket. Klienten må ha en sak før du kan føre timer.");
      }, 120);
    });
    input.addEventListener("keydown", function (e) {
      if (e.key === "ArrowDown") { e.preventDefault(); if (liste.hidden) apne(); aktivIndeks = Math.min(treff.length - 1, aktivIndeks + 1); markerAktiv(); }
      else if (e.key === "ArrowUp") { e.preventDefault(); aktivIndeks = Math.max(0, aktivIndeks - 1); markerAktiv(); }
      else if (e.key === "Enter") {
        // Enter i saksfeltet skal velge sak, aldri sende skjemaet med en sak man ikke har valgt.
        if (!liste.hidden) {
          e.preventDefault();
          if (treff[aktivIndeks]) velg(treff[aktivIndeks].id);
          else if (treff.length === 1) velg(treff[0].id);
        } else if (!valgt) { e.preventDefault(); apne(); }
      } else if (e.key === "Escape") { if (!liste.hidden) { e.stopPropagation(); e.preventDefault(); lukk(); if (valgt) visValgt(); } }
    });
    visValgt();
    wrap.input = input;
    wrap.verdi = function () { return valgt; };
    wrap.sett = function (sid) { valgt = sid; visValgt(); };
    wrap.settFeil = function (tekst) {
      feilEl.textContent = tekst || "";
      if (tekst) input.setAttribute("aria-invalid", "true"); else input.removeAttribute("aria-invalid");
    };
    return wrap;
  }

  // =====================================================================
  // Føringsskjema (time eller utlegg) – brukes inline og i dialog
  // =====================================================================
  var sistBrukteSak = null;
  try { sistBrukteSak = sessionStorage.getItem("timer.sistSak"); } catch (e) { /* */ }
  function huskSak(id) { sistBrukteSak = id; try { sessionStorage.setItem("timer.sistSak", id); } catch (e) { /* */ } }

  // ---------------- Kvittering på utlegg (bilde) ----------------
  /** Lagrer et (rettet) canvas som JPEG, maks 1400 px. */
  async function canvasTilJpeg(kilde, navn) {
    var sk = Math.min(1, 1400 / Math.max(kilde.width, kilde.height));
    var c = document.createElement("canvas");
    c.width = Math.max(1, Math.round(kilde.width * sk)); c.height = Math.max(1, Math.round(kilde.height * sk));
    var ctx = c.getContext("2d");
    ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(kilde, 0, 0, c.width, c.height);
    var blob = await new Promise(function (ok) { c.toBlob(ok, "image/jpeg", 0.72); });
    if (!blob) throw new Error("Bildet kunne ikke gjøres om til JPEG.");
    return { buffer: await blob.arrayBuffer(), navn: String(navn || "kvittering").replace(/\.[^.]+$/, "") + ".jpg", bredde: c.width, hoyde: c.height };
  }

  /** Leser bildefila inn i et canvas (maks 2400 px, riktig vei opp). */
  async function bildeTilCanvas(fil) {
    if (!/^image\//i.test(fil.type || "") || typeof createImageBitmap !== "function") throw new Error("Bare bilder kan legges ved. Ta et bilde eller et skjermbilde av kvitteringen.");
    var bmp;
    try { bmp = await createImageBitmap(fil, { imageOrientation: "from-image" }); }
    catch (e) { try { bmp = await createImageBitmap(fil); } catch (e2) { throw new Error("Bildet kunne ikke leses. Prøv et JPG- eller PNG-bilde."); } }
    var sk = Math.min(1, 2400 / Math.max(bmp.width, bmp.height));
    var c = document.createElement("canvas");
    c.width = Math.max(1, Math.round(bmp.width * sk)); c.height = Math.max(1, Math.round(bmp.height * sk));
    var ctx = c.getContext("2d", { willReadFrequently: true });
    ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(bmp, 0, 0, c.width, c.height);
    if (bmp.close) bmp.close();
    return c;
  }

  /**
   * Skanning: finner kvitteringen i bildet, viser fire hjørner som kan dras, og retter opp utsnittet.
   * Promise<canvas | null> (null = avbrutt).
   */
  function skannDialog(kilde) {
    return new Promise(function (ferdig) {
      var resultat = null;
      var funn = window.Skann ? Skann.finnHjorner(kilde) : { hjorner: [], funnet: false };
      var hj = funn.hjorner.length ? funn.hjorner.map(function (p) { return { x: p.x, y: p.y }; }) : [];
      var W = kilde.width, H = kilde.height;
      var url = kilde.toDataURL("image/jpeg", 0.85);
      var NS = "http://www.w3.org/2000/svg";
      var svg = document.createElementNS(NS, "svg");
      svg.setAttribute("viewBox", "0 0 " + W + " " + H);
      svg.setAttribute("class", "skann-svg");
      var bilde = document.createElementNS(NS, "image");
      bilde.setAttribute("href", url); bilde.setAttribute("width", W); bilde.setAttribute("height", H);
      var skygge = document.createElementNS(NS, "path"); skygge.setAttribute("class", "skann-skygge"); skygge.setAttribute("fill-rule", "evenodd");
      var ramme = document.createElementNS(NS, "polygon"); ramme.setAttribute("class", "skann-ramme");
      svg.appendChild(bilde); svg.appendChild(skygge); svg.appendChild(ramme);
      var r = Math.max(W, H) * 0.028;
      var NAVN = ["øverst til venstre", "øverst til høyre", "nederst til høyre", "nederst til venstre"];
      var hand = hj.map(function (p, i) {
        var g = document.createElementNS(NS, "g");
        g.setAttribute("class", "skann-hjorne"); g.setAttribute("tabindex", "0"); g.setAttribute("role", "slider");
        g.setAttribute("aria-label", "Hjørne " + NAVN[i] + ". Dra, eller bruk piltastene.");
        var stor = document.createElementNS(NS, "circle"); stor.setAttribute("r", r * 1.8); stor.setAttribute("class", "skann-treff");
        var synlig = document.createElementNS(NS, "circle"); synlig.setAttribute("r", r); synlig.setAttribute("class", "skann-prikk");
        g.appendChild(stor); g.appendChild(synlig); svg.appendChild(g);
        return g;
      });
      function tegn() {
        var pts = hj.map(function (p) { return p.x + "," + p.y; }).join(" ");
        ramme.setAttribute("points", pts);
        skygge.setAttribute("d", "M0,0H" + W + "V" + H + "H0Z M" + hj.map(function (p) { return p.x + "," + p.y; }).join(" L") + "Z");
        hand.forEach(function (g, i) { g.setAttribute("transform", "translate(" + hj[i].x + "," + hj[i].y + ")"); });
      }
      function tilBilde(e) {
        var pt = svg.createSVGPoint(); pt.x = e.clientX; pt.y = e.clientY;
        var m = svg.getScreenCTM(); if (!m) return null;
        var q = pt.matrixTransform(m.inverse());
        return { x: Math.max(0, Math.min(W, q.x)), y: Math.max(0, Math.min(H, q.y)) };
      }
      var aktiv = -1;
      hand.forEach(function (g, i) {
        g.addEventListener("pointerdown", function (e) { e.preventDefault(); aktiv = i; try { g.setPointerCapture(e.pointerId); } catch (x) { /* ok */ } g.classList.add("drar"); });
        g.addEventListener("pointermove", function (e) { if (aktiv !== i) return; var q = tilBilde(e); if (q) { hj[i] = q; tegn(); } });
        function slipp() { if (aktiv === i) { aktiv = -1; g.classList.remove("drar"); } }
        g.addEventListener("pointerup", slipp); g.addEventListener("pointercancel", slipp);
        g.addEventListener("keydown", function (e) {
          var steg = Math.max(W, H) * (e.shiftKey ? 0.05 : 0.01), dx = 0, dy = 0;
          if (e.key === "ArrowLeft") dx = -steg; else if (e.key === "ArrowRight") dx = steg; else if (e.key === "ArrowUp") dy = -steg; else if (e.key === "ArrowDown") dy = steg; else return;
          e.preventDefault();
          hj[i] = { x: Math.max(0, Math.min(W, hj[i].x + dx)), y: Math.max(0, Math.min(H, hj[i].y + dy)) }; tegn();
        });
      });
      tegn();
      var hint = el("p", { class: "skann-hint" }, funn.funnet
        ? "Kvitteringen er funnet. Dra hjørnene hvis rammen ikke treffer kantene."
        : "Fant ikke kantene sikkert. Dra de fire hjørnene ut til kvitteringens hjørner.");
      var bruk = el("button", { type: "button", class: "knapp", onclick: async function () {
        bruk.disabled = true; bruk.textContent = "Retter opp …";
        await new Promise(function (ok) { setTimeout(ok, 30); });
        try { resultat = Skann.rettOpp(kilde, hj, 2000); h.lukk(); }
        catch (e) { toast(feilTekst(e), "feil"); bruk.disabled = false; bruk.textContent = "Bruk utsnittet"; }
      } }, "Bruk utsnittet");
      var hele = el("button", { type: "button", class: "knapp sekundaer", onclick: function () { resultat = kilde; h.lukk(); } }, "Bruk hele bildet");
      var tilbake = el("button", { type: "button", class: "knapp tekst", onclick: function () {
        hj = (funn.funnet ? funn.hjorner : Skann.standardHjorner(W, H)).map(function (p) { return { x: p.x, y: p.y }; }); tegn();
      } }, "Tilbakestill");
      var h = aapneDialog({ tittel: "Tilpass kvitteringen", klasse: "dialog-skann",
        innhold: [hint, el("div", { class: "skann-flate" }, svg), tilbake],
        fot: [hele, bruk],
        vedLukk: function () { ferdig(resultat); } });
      bruk.focus();
    });
  }

  function visKvittering(buffer, tittel) {
    var url = URL.createObjectURL(new Blob([buffer], { type: "image/jpeg" }));
    aapneDialog({ tittel: tittel || "Kvittering", klasse: "dialog-kvittering",
      innhold: el("img", { class: "kvittering-stor", src: url, alt: "Bilde av kvitteringen" }),
      vedLukk: function () { URL.revokeObjectURL(url); } });
  }

  /**
   * Boks i utleggsskjemaet. For et nytt utlegg holdes bildene her til utlegget er lagret (lastOpp).
   * For et utlegg som finnes fra før lastes bildet opp med en gang.
   */
  function kvitteringsBoks(linje, vedTolket) {
    var utleggId = linje ? linje.id : null;
    var ventende = [];   // { buffer, navn, bredde, hoyde }
    var urler = [];
    var liste = el("ul", { class: "kvitt-liste" });
    var status = el("p", { class: "felt-hint", "aria-live": "polite" });
    var inputId = uid("kv");
    var kameraId = uid("kv");
    var kamera = el("input", { type: "file", id: kameraId, accept: "image/*", capture: "environment", class: "kvitt-input" });
    var input = el("input", { type: "file", id: inputId, accept: "image/*", class: "kvitt-input" });
    var knappKamera = el("label", { for: kameraId, class: "knapp kvitt-knapp" }, ikon("kamera"), "Skann kvittering");
    var knapp = el("label", { for: inputId, class: "knapp sekundaer kvitt-knapp" }, ikon("binders"), "Last opp bilde");
    var knapper = el("div", { class: "kvitt-knapper" }, kamera, knappKamera, input, knapp);
    var tolkStatus = el("p", { class: "kvitt-tolk", "aria-live": "polite", hidden: true });
    var wrap = el("div", { class: "felt kvitt" }, el("p", { class: "kvitt-etikett" }, "Kvittering"), liste, knapper, status, tolkStatus);
    var tolketAllerede = false;

    function gjeldende() {
      if (!utleggId) return [];
      var u = Store.data().utlegg.find(function (x) { return x.id === utleggId; });
      return (u && u.vedlegg) || [];
    }
    function mini(hentBuffer, navn, fjern) {
      var img = el("img", { class: "kvitt-mini", alt: "" });
      var vis = el("button", { type: "button", class: "kvitt-vis", "aria-label": "Vis kvittering " + navn }, img);
      var buf = null;
      Promise.resolve().then(hentBuffer).then(function (b) {
        buf = b;
        var url = URL.createObjectURL(new Blob([b], { type: "image/jpeg" }));
        urler.push(url); img.src = url;
      }).catch(function () { vis.textContent = "Bildet kunne ikke hentes"; });
      vis.addEventListener("click", function () { if (buf) visKvittering(buf, "Kvittering"); });
      return el("li", { class: "kvitt-rad" }, vis,
        el("button", { type: "button", class: "knapp tekst fare liten", onclick: fjern, "aria-label": "Fjern kvittering " + navn }, "Fjern"));
    }
    function tegn() {
      urler.forEach(function (u) { URL.revokeObjectURL(u); }); urler = [];
      tom(liste);
      gjeldende().forEach(function (v) {
        liste.appendChild(mini(function () { return Store.hentKvittering(v.sti); }, v.navn, async function () {
          try { await Store.fjernKvittering(utleggId, v.sti); tegn(); toast("Kvitteringen er fjernet.", "ok"); }
          catch (e) { toast(feilTekst(e), "feil"); }
        }));
      });
      ventende.forEach(function (b, i) {
        liste.appendChild(mini(function () { return b.buffer; }, b.navn, function () { ventende.splice(i, 1); tegn(); }));
      });
      var n = gjeldende().length + ventende.length;
      status.textContent = n ? (utleggId ? "" : "Bildet lagres sammen med utlegget.") : "Skann: appen finner kanten på kvitteringen og leser beløp og dato. Bildet følger med i Excel-fila til regnskap. Kun bilder (ikke PDF).";
      knappKamera.lastChild.textContent = n ? "Skann en side til" : "Skann kvittering";
      knappKamera.hidden = knapp.hidden = n >= 4;
    }
    async function tolkBilde(c) {
      if (!vedTolket || !window.Skann || tolketAllerede) return;
      tolketAllerede = true;
      tolkStatus.hidden = false;
      tolkStatus.className = "kvitt-tolk";
      tolkStatus.textContent = "Leser kvitteringen …";
      try {
        var f = await Skann.tolk(c, function (st, p) {
          if (/load|initiali/i.test(st) && p < 1) tolkStatus.textContent = "Henter tekstlesing (første gang tar det litt tid) …";
          else if (/recogni/i.test(st)) tolkStatus.textContent = "Leser kvitteringen … " + Math.round(p * 100) + " %";
        });
        var biter = vedTolket(f) || [];
        tolkStatus.className = "kvitt-tolk " + (biter.length ? "ok" : "info");
        tolkStatus.textContent = biter.length
          ? "Lest fra kvitteringen: " + biter.join(", ") + ". Kontroller før du lagrer."
          : "Fant ikke beløp eller dato på kvitteringen. Fyll inn selv.";
      } catch (e) {
        console.error(e);
        tolketAllerede = false;
        tolkStatus.className = "kvitt-tolk info";
        tolkStatus.textContent = "Kunne ikke lese teksten på kvitteringen. Fyll inn beløp og dato selv.";
      }
    }
    async function vedFil(felt, skann) {
      var filer = Array.prototype.slice.call(felt.files || []);
      felt.value = "";
      for (var i = 0; i < filer.length; i++) {
        if (gjeldende().length + ventende.length >= 4) { toast("Maks fire bilder per utlegg.", "info"); break; }
        try {
          status.textContent = "Behandler bildet …";
          if (document.activeElement && document.activeElement.blur) document.activeElement.blur();
          var c = await bildeTilCanvas(filer[i]);
          var rettet = skann === false ? c : await skannDialog(c);
          if (!rettet) { status.textContent = ""; continue; }
          var b = await canvasTilJpeg(rettet, filer[i].name);
          if (utleggId) { await Store.leggTilKvittering(utleggId, b); toast("Kvitteringen er lagt ved.", "ok"); }
          else ventende.push(b);
          tegn();
          tolkBilde(rettet);
        } catch (e) { toast(feilTekst(e), "feil"); }
      }
      tegn();
    }
    kamera.addEventListener("change", function () { vedFil(kamera, true); });
    input.addEventListener("change", function () { vedFil(input, true); });
    tegn();
    wrap.antall = function () { return gjeldende().length + ventende.length; };
    /** Laster opp bildene som venter, etter at et nytt utlegg er lagret. Returnerer antall som feilet. */
    wrap.lastOpp = async function (id) {
      var feil = 0;
      utleggId = id;
      var ko = ventende; ventende = [];
      for (var i = 0; i < ko.length; i++) {
        try { await Store.leggTilKvittering(id, ko[i]); } catch (e) { console.error(e); feil++; }
      }
      return feil;
    };
    wrap.nullstill = function () { utleggId = null; ventende = []; tolketAllerede = false; tolkStatus.hidden = true; tegn(); };
    return wrap;
  }

  function foringsskjema(o) {
    o = o || {};
    var linje = o.linje || null;
    var type = o.type || (linje && linje.belop !== undefined ? "utlegg" : "time");
    var standardSak = (linje && linje.sakId) || o.sakId || (Store.sak(sistBrukteSak) && Store.sak(sistBrukteSak).status !== "avsluttet" ? sistBrukteSak : "");

    var form = el("form", { class: "foring", novalidate: true });
    var typeVelger = null;
    if (!linje) {
      var tId = uid("type");
      typeVelger = el("div", { class: "segment", role: "radiogroup", "aria-label": "Type føring" },
        el("input", { type: "radio", name: tId, id: tId + "-t", value: "time", checked: type === "time" }),
        el("label", { for: tId + "-t" }, "Timer"),
        el("input", { type: "radio", name: tId, id: tId + "-u", value: "utlegg", checked: type === "utlegg" }),
        el("label", { for: tId + "-u" }, "Utlegg / kvittering"));
      typeVelger.addEventListener("change", function (e) { type = e.target.value; byggFelter(); if (o.vedTypeEndring) o.vedTypeEndring(type); });
    }

    var sakF = sakVelger({ etikett: "Sak", verdi: standardSak, vedEndring: function () { oppdaterSats(); oppdaterSum(); } });
    var datoF = felt({ etikett: "Dato", type: "date", verdi: (linje && linje.dato) || o.dato || Store.idag(), paakrevd: true });
    var timerF = felt({ etikett: "Timer", verdi: linje && linje.timer != null ? tTall(linje.timer) : (o.timer != null ? tTall(o.timer) : ""), inputmode: "decimal", placeholder: "1,5 eller 1:30", paakrevd: true, enterkeyhint: "next", klasse: "felt-timer" });
    var hurtig = el("div", { class: "hurtigtimer", role: "group", "aria-label": "Hurtigvalg timer" },
      [0.25, 0.5, 1, 1.5, 2, 3].map(function (h) {
        return el("button", { type: "button", class: "hurtig", onclick: function () { timerF.input.value = tTall(h); timerF.settFeil(""); oppdaterSum(); } }, tTall(h));
      }));
    var beskrF = felt({ etikett: "Beskrivelse", type: "textarea", rader: 2, verdi: linje ? linje.beskrivelse : "", placeholder: "Hva ble gjort?" });
    var fakturerbarF = bryter({ etikett: "Fakturerbar", verdi: linje ? linje.fakturerbar !== false : true });
    var satsF = felt({ etikett: "Timesats", verdi: linje && linje.sats != null ? String(linje.sats) : "", inputmode: "decimal", hint: "Hentes fra saken. Endre bare ved avvikende sats.", klasse: "felt-sats" });
    var belopF = felt({ etikett: "Beløp (kr)", verdi: linje && linje.belop != null ? String(linje.belop).replace(".", ",") : "", inputmode: "decimal", paakrevd: true });
    var mvaF = bryter({ etikett: "MVA-pliktig utlegg", verdi: linje ? !!linje.mvaPliktig : false });
    var rort = { belop: !!linje, dato: !!(linje || o.dato), beskr: !!(linje && linje.beskrivelse) };
    var kvittF = kvitteringsBoks(linje && linje.belop !== undefined ? linje : null, function (f) {
      var biter = [];
      if (f.belop != null && !belopF.input.readOnly && (!rort.belop || !belopF.input.value.trim())) {
        belopF.input.value = f.belop.toFixed(2).replace(".", ","); belopF.settFeil(""); biter.push("beløp " + kr(f.belop));
      }
      if (f.dato && !rort.dato) { datoF.input.value = f.dato; biter.push("dato " + dato(f.dato)); }
      if (f.sted && !beskrF.input.value.trim()) { beskrF.input.value = f.sted; biter.push("«" + f.sted + "»"); }
      if (f.mva != null) biter.push("mva " + kr(f.mva) + " (står på kvitteringen)");
      return biter;
    });
    belopF.input.addEventListener("input", function () { rort.belop = true; });
    // Kjøregodtgjørelse etter statens sats (se js/satser.js)
    var redigererTime = !!(linje && type === "time");
    var kmF = felt({ etikett: "Kjøring (km)", verdi: linje && linje.km != null ? tTall(linje.km) : "", inputmode: "decimal", placeholder: "f.eks. 42", klasse: "felt-km",
      hint: "Valgfritt. Faktureres som kjøregodtgjørelse etter statens sats." });
    var kmInfo = el("p", { class: "km-info", "aria-live": "polite" });
    kmF.appendChild(kmInfo);
    function kmBeregn() {
      var km = tolkBelop(kmF.input.value);
      if (!kmF.input.value.trim()) return { tom: true };
      if (!isFinite(km) || km <= 0 || km > 5000) return { feil: "Skriv antall km, f.eks. 42 eller 12,5." };
      var st = window.Satser ? Satser.kmSats(datoF.input.value) : null;
      if (!st) return { feil: "Ingen statlig sats er registrert for denne datoen. Før beløpet som vanlig utlegg." };
      return { km: Math.round(km * 10) / 10, sats: st.sats, belop: Math.round(km * st.sats * 100) / 100, st: st };
    }
    function kmTekst(k) { return "Kjøregodtgjørelse " + tTall(k.km) + " km à " + kr(k.sats); }
    function oppdaterKm() {
      var k = kmBeregn();
      kmF.settFeil(k.feil || "");
      // Kjøregodtgjørelse trenger ingen kvittering.
      kvittF.hidden = type !== "utlegg" || !(k.tom || k.feil);
      if (k.tom || k.feil) {
        kmInfo.textContent = "";
        if (type === "utlegg" && belopF.input.readOnly) { belopF.input.readOnly = false; }
        return;
      }
      kmInfo.textContent = tTall(k.km) + " km × " + kr(k.sats) + " = " + kr(k.belop) + " · statens sats fra " + dato(k.st.fra) +
        (k.st.ubekreftet ? ". OBS: avtaleperioden er utløpt – sjekk om satsen er endret." : "");
      if (type === "utlegg") {
        belopF.input.value = String(k.belop).replace(".", ",");
        belopF.input.readOnly = true;
        belopF.settFeil("");
      }
    }
    var sumEl = el("p", { class: "foring-sum", "aria-live": "polite" });
    var satsDetaljer = el("details", { class: "foring-mer" }, el("summary", null, "Avvikende timesats"), satsF);
    if (linje && linje.sats != null && Store.sak(linje.sakId) && Number(linje.sats) !== Number(Store.sak(linje.sakId).timepris)) satsDetaljer.open = true;

    var felterBoks = el("div", { class: "foring-felter" });
    var lagre = el("button", { type: "submit", class: "knapp" }, linje ? "Lagre endringer" : (type === "utlegg" ? "Lagre utlegg" : "Lagre føring"));
    var knapper = el("div", { class: "knapperad" }, lagre, o.ekstraKnapper || null);

    function oppdaterSats() {
      var s = Store.sak(sakF.verdi());
      if (!satsDetaljer.open || !satsF.input.value) satsF.input.value = s ? String(s.timepris) : "";
    }
    function oppdaterSum() {
      if (type !== "time") { sumEl.textContent = ""; return; }
      var h = tolkTimer(timerF.input.value);
      var sats = tolkBelop(satsF.input.value);
      if (!isFinite(sats)) { var s = Store.sak(sakF.verdi()); sats = s ? s.timepris : NaN; }
      if (!fakturerbarF.input.checked) { sumEl.textContent = isFinite(h) ? t(h) + " · ikke fakturerbart" : ""; return; }
      sumEl.textContent = isFinite(h) && isFinite(sats) ? t(h) + " × " + krHel(sats) + " = " + kr(h * sats) : "";
    }
    function byggFelter() {
      tom(felterBoks);
      if (type === "time") {
        felterBoks.appendChild(el("div", { class: "foring-grid" }, sakF, datoF, el("div", { class: "felt-gruppe-timer" }, timerF, hurtig), beskrF));
        felterBoks.appendChild(el("div", { class: "foring-bunn" }, fakturerbarF, satsDetaljer, sumEl));
        if (!redigererTime) felterBoks.appendChild(kmF);
        lagre.textContent = linje ? "Lagre endringer" : "Lagre føring";
      } else {
        if (!linje) felterBoks.appendChild(kvittF);
        felterBoks.appendChild(el("div", { class: "foring-grid" }, sakF, datoF, belopF, beskrF));
        if (linje) felterBoks.appendChild(kvittF);
        felterBoks.appendChild(kmF);
        felterBoks.appendChild(el("div", { class: "foring-bunn" }, mvaF));
        lagre.textContent = linje ? "Lagre endringer" : "Lagre utlegg";
      }
      oppdaterSum();
      oppdaterKm();
    }
    var satsVarsel = el("p", { class: "felt-varsel", "aria-live": "polite" });
    satsF.appendChild(satsVarsel);
    function sjekkSats() { satsVarsel.textContent = satsF.input.value.trim() && prisUvanlig(tolkBelop(satsF.input.value)) ? prisVarselTekst() : ""; }
    timerF.input.addEventListener("input", function () { timerF.settFeil(""); oppdaterSum(); });
    satsF.input.addEventListener("input", function () { sjekkSats(); oppdaterSum(); });
    fakturerbarF.input.addEventListener("change", oppdaterSum);
    kmF.input.addEventListener("input", function () {
      // Kjøring er en del av tjenesten og faktureres med mva.
      if (type === "utlegg" && kmF.input.value.trim()) mvaF.input.checked = true;
      oppdaterKm();
    });
    datoF.input.addEventListener("change", oppdaterKm);
    datoF.input.addEventListener("input", function () { rort.dato = true; });

    form.addEventListener("submit", async function (e) {
      e.preventDefault();
      var ok = true;
      var sid = sakF.verdi();
      if (!sid) { sakF.settFeil("Velg en sak."); ok = false; }
      if (!datoF.input.value) { datoF.settFeil("Velg dato."); ok = false; } else datoF.settFeil("");
      var data = { sakId: sid, dato: datoF.input.value, beskrivelse: beskrF.input.value };
      var kmT = null, kmU = null;
      if (type === "time") {
        var h = tolkTimer(timerF.input.value);
        if (!isFinite(h) || h <= 0 || h > 24) { timerF.settFeil("Skriv timer som 1,5 eller 1:30 (maks 24)."); ok = false; }
        else timerF.settFeil("");
        var sats = satsF.input.value.trim() ? tolkBelop(satsF.input.value) : (Store.sak(sid) ? Store.sak(sid).timepris : 0);
        if (!isFinite(sats)) { satsF.settFeil("Ugyldig sats."); satsDetaljer.open = true; ok = false; }
        data.timer = h; data.sats = sats; data.fakturerbar = fakturerbarF.input.checked;
        kmT = redigererTime ? { tom: true } : kmBeregn();
        if (kmT.feil) { kmF.settFeil(kmT.feil); ok = false; }
      } else {
        kmU = kmBeregn();
        if (kmU.feil) { kmF.settFeil(kmU.feil); ok = false; }
        else if (!kmU.tom) {
          belopF.input.value = String(kmU.belop).replace(".", ",");
          if (!beskrF.input.value.trim()) beskrF.input.value = kmTekst(kmU);
          data.beskrivelse = beskrF.input.value;
        }
        var b = tolkBelop(belopF.input.value);
        if (!isFinite(b) || b <= 0) { belopF.settFeil("Skriv et beløp, f.eks. 350 eller 1 243,50."); ok = false; } else belopF.settFeil("");
        if (!beskrF.input.value.trim()) { beskrF.settFeil("Skriv hva utlegget gjelder."); ok = false; } else beskrF.settFeil("");
        data.belop = b; data.mvaPliktig = mvaF.input.checked;
        if (kmU && !kmU.tom && !kmU.feil) { data.km = kmU.km; data.kmSats = kmU.sats; data.belop = kmU.belop; }
        else if (linje && linje.km != null) { data.km = null; data.kmSats = null; }
      }
      if (!ok) { var f = form.querySelector("[aria-invalid=true]"); if (f) f.focus(); return; }
      lagre.disabled = true;
      try {
        var res;
        if (linje) res = type === "time" ? await Store.endreTime(linje.id, data) : await Store.endreUtlegg(linje.id, data);
        else res = type === "time" ? await Store.leggTilTime(data) : await Store.leggTilUtlegg(data);
        if (!linje && type === "time" && kmT && !kmT.tom && !kmT.feil) {
          await Store.leggTilUtlegg({
            sakId: sid, dato: data.dato, timeId: res.id, km: kmT.km, kmSats: kmT.sats, belop: kmT.belop, mvaPliktig: true,
            beskrivelse: kmTekst(kmT) + (data.beskrivelse ? " – " + String(data.beskrivelse).trim().split("\n")[0].slice(0, 80) : "")
          });
          res.kmLagret = kmT;
        }
        if (!linje && type === "utlegg" && !kvittF.hidden && kvittF.antall()) {
          var antKv = kvittF.antall();
          var feilKv = await kvittF.lastOpp(res.id);
          if (feilKv) toast("Utlegget er lagret, men " + (feilKv === antKv ? "kvitteringen" : feilKv + " av bildene") + " kunne ikke lastes opp. Åpne utlegget under «Førte timer» og legg ved bildet på nytt.", "feil");
          else res.kvitteringer = antKv;
        }
        huskSak(sid);
        if (o.vedLagret) o.vedLagret(res, type);
        if (!linje && o.nullstill !== false) {
          timerF.input.value = ""; beskrF.input.value = ""; belopF.input.value = ""; kmF.input.value = ""; belopF.input.readOnly = false; kmInfo.textContent = "";
          rort.belop = false; rort.dato = !!o.dato;
          kvittF.nullstill(); kvittF.hidden = type !== "utlegg";
          oppdaterSum();
        }
      } catch (err) {
        toast(feilTekst(err), "feil");
      } finally {
        lagre.disabled = false;
      }
    });

    if (typeVelger) form.appendChild(typeVelger);
    form.appendChild(felterBoks);
    form.appendChild(knapper);
    oppdaterSats();
    sjekkSats();
    byggFelter();
    form.sakFelt = sakF;
    form.timerFelt = timerF;
    form.beskrFelt = beskrF;
    form.sett = function (v) {
      if (v.sakId) { sakF.sett(v.sakId); oppdaterSats(); }
      if (v.timer != null) timerF.input.value = tTall(v.timer);
      if (v.beskrivelse != null) beskrF.input.value = v.beskrivelse;
      oppdaterSum();
    };
    form.fokuser = function () {
      if (!sakF.verdi()) sakF.input.focus();
      else if (type === "time") timerF.input.focus();
      else belopF.input.focus();
    };
    return form;
  }

  /** Siste føring som ble lagret i denne økten – vises øverst under «Førte timer». */
  var sistFort = null;
  function linjeTekst(l) {
    var s = Store.sak(l.sakId);
    return (l.belop !== undefined ? kr(l.belop) : t(l.timer)) + " på " + (s ? kundeNavn(s.kundeId) + " – " + s.saksnr + " " + s.navn : "(ukjent sak)");
  }

  function hurtigforing(forhånd) {
    if (!Store.data().saker.some(function (s) { return s.status !== "avsluttet"; })) {
      toast("Opprett en sak først – under Saker og kunder eller Ny oppdragsbekreftelse.", "info");
      gaaTil("saker");
      return;
    }
    var h, fortsett = false;
    var kvittering = el("p", { class: "foring-kvittering", role: "status", hidden: true });
    var flere = el("button", { type: "submit", class: "knapp sekundaer" }, "Lagre og før ny");
    var skjema = foringsskjema(Object.assign({}, forhånd || {}, {
      ekstraKnapper: flere,
      vedTypeEndring: function (ty) { var t0 = h && h.dialog.querySelector(".dialog-hode h2"); if (t0) t0.textContent = ty === "utlegg" ? "Nytt utlegg" : "Før timer"; },
      vedLagret: function (res, type) {
        sistFort = { id: res.id, utlegg: type === "utlegg" };
        if (visning && visning.oppdater) visning.oppdater();
        var tekst = (type === "utlegg" ? "Utlegget er lagret: " : "Føringen er lagret: ") + linjeTekst(res) + (res.kmLagret ? " + " + tTall(res.kmLagret.km) + " km (" + kr(res.kmLagret.belop) + ")" : "") + (res.kvitteringer ? ", med kvittering" : "") + ".";
        if (fortsett) {
          fortsett = false;
          kvittering.textContent = tekst + " Du kan føre neste.";
          kvittering.hidden = false;
          skjema.fokuser();
          return;
        }
        h.lukk();
        toast(tekst, "ok", { varighet: 9000 });
      }
    }));
    // Hvilken knapp som ble brukt avgjør om dialogen blir stående. Enter i et felt = «Lagre føring».
    skjema.addEventListener("click", function (e) { if (e.target && e.target.type === "submit") fortsett = e.target === flere; }, true);
    h = aapneDialog({ tittel: forhånd && forhånd.type === "utlegg" ? "Nytt utlegg" : "Før timer", innhold: [kvittering, skjema], klasse: "dialog-foring" });
    skjema.fokuser();
  }

  function redigerLinje(linje) {
    var erUtlegg = linje.belop !== undefined;
    if (Store.erLast(linje)) {
      toast("Linjen er sendt til regnskap og er låst.", "info");
      return;
    }
    var h;
    var slett = el("button", { type: "button", class: "knapp tekst fare", onclick: async function () {
      var harKm = !erUtlegg && Store.data().utlegg.some(function (u) { return u.timeId === linje.id && !Store.erLast(u); });
      var ok = await bekreft({ tittel: erUtlegg ? "Slette utlegget?" : "Slette føringen?", tekst: (Store.sak(linje.sakId) || {}).saksnr + " · " + dato(linje.dato) + " · " + (erUtlegg ? kr(linje.belop) : t(linje.timer)) + (linje.beskrivelse ? " – " + linje.beskrivelse : "") + (harKm ? ". Kjøringen som ble ført sammen med timen slettes også." : ""), ok: "Slett", farlig: true });
      if (!ok) return;
      try {
        if (erUtlegg) await Store.slettUtlegg(linje.id); else await Store.slettTime(linje.id);
        h.lukk();
        toast(erUtlegg ? "Utlegget er slettet." : "Føringen er slettet.", "ok");
      } catch (e) { toast(feilTekst(e), "feil"); }
    } }, "Slett");
    var flytt = el("button", { type: "button", class: "knapp sekundaer", onclick: function () { h.lukk(); flyttDialog([linje]); } }, "Flytt til annen sak");
    var s0 = Store.sak(linje.sakId);
    var hvor = el("p", { class: "foring-hvor" }, "Ført på: ", el("strong", null, s0 ? kundeNavn(s0.kundeId) : "(ukjent klient)"), s0 ? " – " + s0.saksnr + " " + s0.navn : "");
    var skjema = foringsskjema({ linje: linje, type: erUtlegg ? "utlegg" : "time", ekstraKnapper: [flytt, slett], vedLagret: function (res) { h.lukk(); toast("Endringene er lagret: " + linjeTekst(res) + ".", "ok"); } });
    h = aapneDialog({ tittel: erUtlegg ? "Rediger utlegg" : "Rediger føring", innhold: [hvor, skjema], klasse: "dialog-foring" });
  }

  // =====================================================================
  // Flytte føringer som er ført på feil sak
  // =====================================================================
  function flyttDialog(linjer, vedFerdig) {
    linjer = linjer.filter(function (l) { return !Store.erLast(l); });
    if (!linjer.length) { toast("Føringer som er sendt til regnskap kan ikke flyttes.", "info"); return; }
    var h;
    var timer = linjer.filter(function (l) { return l.belop === undefined; });
    var fraSaker = {};
    linjer.forEach(function (l) { fraSaker[l.sakId] = true; });
    var fraIder = Object.keys(fraSaker);
    var valgteIder = {};
    linjer.forEach(function (l) { valgteIder[l.id] = true; });
    // Kjøring som er koblet til en time følger alltid med.
    var km = Store.data().utlegg.filter(function (u) { return u.timeId && valgteIder[u.timeId] && !valgteIder[u.id]; });
    function sakTekst(id) { var s = Store.sak(id); return s ? kundeNavn(s.kundeId) + " – " + s.saksnr + " " + s.navn : "(ukjent sak)"; }

    var hva;
    if (linjer.length === 1) {
      var l = linjer[0];
      hva = [
        el("p", null, el("span", { class: "flytt-etikett" }, "Flytter"), el("strong", null, l.belop !== undefined ? kr(l.belop) : t(l.timer)), " · " + dato(l.dato) + (l.beskrivelse ? " · " + l.beskrivelse : "")),
        el("p", null, el("span", { class: "flytt-etikett" }, "Fra"), el("strong", null, sakTekst(l.sakId)))
      ];
    } else {
      var sumT = timer.reduce(function (a, x) { return a + Number(x.timer || 0); }, 0);
      hva = [
        el("p", null, el("span", { class: "flytt-etikett" }, "Flytter"), el("strong", null, linjer.length + " føringer"), sumT ? " · " + t(sumT) : ""),
        el("p", null, el("span", { class: "flytt-etikett" }, "Fra"), ""),
        el("ul", { class: "flytt-fra" }, fraIder.map(function (id) {
          var n = linjer.filter(function (x) { return x.sakId === id; }).length;
          return el("li", null, el("strong", null, sakTekst(id)), " (" + n + (n === 1 ? " føring)" : " føringer)"));
        }))
      ];
    }
    var info = el("div", { class: "flytt-info", "aria-live": "polite" });
    var ok = el("button", { type: "button", class: "knapp", disabled: true }, "Flytt");
    var avbryt = el("button", { type: "button", class: "knapp sekundaer", onclick: function () { h.lukk(); } }, "Avbryt");
    var velger = sakVelger({ etikett: "Til sak", verdi: "", utelat: fraIder.length === 1 ? fraIder[0] : null, vedEndring: tegn });

    function tegn() {
      var til = Store.sak(velger.verdi());
      tom(info);
      var skalFlyttes = til ? linjer.filter(function (x) { return x.sakId !== til.id; }) : [];
      ok.disabled = !skalFlyttes.length;
      ok.textContent = til ? "Flytt til " + kundeNavn(til.kundeId) : "Flytt";
      if (!til) return;
      info.appendChild(el("p", null, el("span", { class: "flytt-etikett" }, "Til"), el("strong", null, sakTekst(til.id))));
      if (!skalFlyttes.length) { info.appendChild(el("p", { class: "felt-feil" }, "Føringene står allerede på denne saken.")); return; }
      var for_ = 0, etter = 0, nyPris = 0, avvik = 0, gml = null;
      timer.forEach(function (x) {
        if (x.sakId === til.id) return;
        var fra = Store.sak(x.sakId);
        var fakt = x.fakturerbar !== false;
        var folger = fra && Number(x.sats) === Number(fra.timepris);
        var nySats = folger ? Number(til.timepris) || 0 : Number(x.sats);
        if (folger && nySats !== Number(x.sats)) { nyPris++; gml = Number(x.sats); }
        if (!folger) avvik++;
        if (fakt) { for_ += Number(x.timer) * Number(x.sats); etter += Number(x.timer) * nySats; }
      });
      if (nyPris) {
        info.appendChild(el("p", { class: "flytt-pris" }, (timer.length === 1
          ? "Timeprisen endres fra " + krHel(gml) + " til " + krHel(til.timepris) + ", som er satsen på den nye saken."
          : "Timeprisen følger den nye saken (" + krHel(til.timepris) + ") for " + nyPris + (nyPris === 1 ? " føring." : " føringer.")) +
          (for_ !== etter ? " Beløp: " + kr(for_) + " → " + kr(etter) + "." : "")));
      }
      if (avvik) info.appendChild(el("p", null, avvik === 1 && timer.length === 1 ? "Føringen har avvikende timesats (" + krHel(timer[0].sats) + "). Den beholdes." : avvik + (avvik === 1 ? " føring har" : " føringer har") + " avvikende timesats. Den beholdes."));
      if (km.length) {
        var kmSum = km.reduce(function (a, u) { return a + Number(u.belop || 0); }, 0);
        info.appendChild(el("p", null, "Kjøringen som ble ført sammen med " + (timer.length === 1 ? "timen" : "timene") + " (" + kr(kmSum) + ") flyttes også."));
      }
    }

    ok.addEventListener("click", async function () {
      var til = Store.sak(velger.verdi());
      if (!til) return;
      ok.disabled = true;
      try {
        var bilde = await Store.flyttLinjer(linjer.map(function (x) { return x.id; }), til.id);
        var fraNavn = fraIder.length === 1 ? kundeNavn((Store.sak(fraIder[0]) || {}).kundeId) : "flere saker";
        var samme = fraIder.length === 1 && (Store.sak(fraIder[0]) || {}).kundeId === til.kundeId;
        var hvaTekst = linjer.length === 1 ? (linjer[0].belop !== undefined ? kr(linjer[0].belop) : t(linjer[0].timer)) : linjer.length + " føringer";
        h.lukk();
        if (vedFerdig) vedFerdig();
        toast("Flyttet " + hvaTekst + " fra " + (samme ? "sak " + (Store.sak(fraIder[0]) || {}).saksnr : fraNavn) + " til " + kundeNavn(til.kundeId) + " – " + til.saksnr + ".", "ok", {
          varighet: 15000,
          handling: { tekst: "Angre", fn: async function () {
            try { await Store.angreFlytting(bilde); toast("Flyttingen er angret.", "ok"); }
            catch (e) { toast(feilTekst(e), "feil"); }
          } }
        });
      } catch (e) {
        ok.disabled = false;
        toast(feilTekst(e), "feil");
        h.lukk();
      }
    });

    h = aapneDialog({
      tittel: "Flytt til annen sak", klasse: "dialog-flytt",
      innhold: el("div", { class: "flytt" }, hva, velger, info),
      fot: [avbryt, ok]
    });
    velger.input.focus();
  }

  // =====================================================================
  // Stoppeklokke (én om gangen, i sessionStorage/demo: localStorage – kun sak-ID og starttid)
  // =====================================================================
  var KLOKKE = "timer.klokke";
  function klokkeLager() { return erDemo() ? window.localStorage : window.sessionStorage; }
  function hentKlokke() { try { var v = klokkeLager().getItem(KLOKKE); return v ? JSON.parse(v) : null; } catch (e) { return null; } }
  function settKlokke(v) { try { if (v) klokkeLager().setItem(KLOKKE, JSON.stringify(v)); else klokkeLager().removeItem(KLOKKE); } catch (e) { /* */ } oppdaterKlokkeVisning(); }
  function klokkeTekst(ms) {
    var s = Math.floor(ms / 1000);
    return pad(Math.floor(s / 3600)) + ":" + pad(Math.floor(s / 60) % 60) + ":" + pad(s % 60);
  }
  var klokkeIntervall = null;
  var klokkeLyttere = [];
  function oppdaterKlokkeVisning() {
    var k = hentKlokke();
    klokkeLyttere.forEach(function (f) { f(k); });
    if (k && !klokkeIntervall) klokkeIntervall = setInterval(function () { var kk = hentKlokke(); klokkeLyttere.forEach(function (f) { f(kk); }); }, 1000);
    if (!k && klokkeIntervall) { clearInterval(klokkeIntervall); klokkeIntervall = null; }
  }

  /** Stoppeklokken i egen dialog. Stopp åpner «Før timer» med sak og tid fylt inn. */
  function klokkeDialog() {
    var h;
    var velger = sakVelger({ etikett: "Sak for stoppeklokken", verdi: "" });
    var visTid = el("p", { class: "klokke-tid", "aria-live": "off" }, "00:00:00");
    var knapp = el("button", { type: "button", class: "knapp" });
    var forkast = el("button", { type: "button", class: "knapp tekst", hidden: true }, "Forkast");
    var klokkeSak = el("p", { class: "klokke-sak" });
    function tegn(k) {
      if (k) {
        visTid.textContent = klokkeTekst(Date.now() - k.start);
        knapp.textContent = "Stopp og før";
        velger.hidden = true; forkast.hidden = false;
        var s = Store.sak(k.sakId);
        klokkeSak.textContent = s ? kundeNavn(s.kundeId) + " – " + s.saksnr + " " + s.navn : "";
        klokkeSak.hidden = false;
      } else {
        visTid.textContent = "00:00:00";
        knapp.textContent = "Start";
        velger.hidden = false; forkast.hidden = true; klokkeSak.hidden = true;
      }
    }
    knapp.addEventListener("click", function () {
      var k = hentKlokke();
      if (!k) {
        var sid = velger.verdi();
        if (!sid) { velger.settFeil("Velg sak før du starter."); velger.input.focus(); return; }
        settKlokke({ sakId: sid, start: Date.now() });
        h.lukk();
        toast("Stoppeklokken er startet. Trykk på klokken øverst for å stoppe.", "info");
      } else {
        var timer = Math.max(0.25, Math.ceil((Date.now() - k.start) / (15 * 60 * 1000)) / 4);
        settKlokke(null);
        h.lukk();
        hurtigforing({ sakId: k.sakId, timer: timer });
      }
    });
    forkast.addEventListener("click", async function () {
      if (await bekreft({ tittel: "Forkaste stoppeklokken?", tekst: "Tiden som er målt blir ikke ført.", ok: "Forkast", farlig: true })) { settKlokke(null); h.lukk(); }
    });
    klokkeLyttere.push(tegn);
    h = aapneDialog({
      tittel: "Stoppeklokke", klasse: "smal",
      innhold: el("div", { class: "klokke" }, velger, klokkeSak, visTid, el("div", { class: "knapperad" }, knapp, forkast),
        el("p", { class: "felt-hint" }, "Tiden rundes opp til nærmeste kvarter når du stopper.")),
      vedLukk: function () { klokkeLyttere = klokkeLyttere.filter(function (f) { return f !== tegn; }); }
    });
    tegn(hentKlokke());
  }

  // =====================================================================
  // Applikasjonsskall
  // =====================================================================
  var SEKSJONER = [
    { id: "oversikt", tittel: "Oversikt", ikon: "oversikt" },
    { id: "timer", tittel: "Førte timer", kort: "Førte", ikon: "timer" },
    { id: "saker", tittel: "Saker og kunder", kort: "Saker", ikon: "saker" },
    { id: "oppdrag", tittel: "Ny oppdragsbekreftelse", kort: "Oppdrag", ikon: "oppdrag" },
    { id: "faktura", tittel: "Fakturering", ikon: "faktura" },
    { id: "rapport", tittel: "Rapport", ikon: "rapport" },
    { id: "innst", tittel: "Innstillinger", ikon: "innst" }
  ];
  var aktiv = "oversikt";
  var visning = null;      // { node, oppdater }
  var hovedEl, tittelEl, navKnapper = {}, varselOmr, klokkeChip;

  function gaaTil(id, opts) {
    aktiv = id;
    var s = SEKSJONER.find(function (x) { return x.id === id; });
    tittelEl.textContent = s.tittel;
    document.title = s.tittel + " – Timeføring";
    Object.keys(navKnapper).forEach(function (k) {
      navKnapper[k].forEach(function (b) { if (k === id) b.setAttribute("aria-current", "page"); else b.removeAttribute("aria-current"); });
    });
    var fabrikk = { oversikt: visOversikt, timer: visTimer, saker: visSaker, oppdrag: visOppdrag, faktura: visFaktura, rapport: visRapport, innst: visInnst }[id];
    visning = fabrikk(opts || {});
    erstatt(hovedEl, visning.node);
    window.scrollTo(0, 0);
    if (!opts || !opts.ikkeFokus) hovedEl.focus({ preventScroll: true });
  }

  function oppdaterAlt() {
    oppdaterVarsler();
    if (visning && visning.oppdater) visning.oppdater();
  }

  function oppdaterVarsler() {
    var i = Store.innst();
    tom(varselOmr);
    if (!i.mottakerEpost) {
      varselOmr.appendChild(el("button", { type: "button", class: "chip chip-advarsel chip-knapp", onclick: function () { gaaTil("innst"); } }, ikon("advarsel"), "Mangler e-post til View"));
    }
    if (!i.sendingAktiv) {
      varselOmr.appendChild(el("button", { type: "button", class: "chip chip-advarsel chip-knapp", onclick: function () { gaaTil("innst"); } }, ikon("advarsel"), "Automatisk sending er av"));
    }
    var uteblitt = uteblittSending();
    if (uteblitt) {
      varselOmr.appendChild(el("button", { type: "button", class: "chip chip-advarsel chip-knapp", title: "Det ligger timer/utlegg fra før " + dato(uteblitt) + " som ikke er sendt til regnskap. Send manuelt fra «Til regnskap».", onclick: function () { gaaTil("faktura"); } }, ikon("advarsel"), "Sendingen " + dato(uteblitt) + " gikk ikke – send manuelt"));
    }
    var fs = Store.filStatus();
    if (fs.feil) varselOmr.appendChild(chip("Grunnlaget ble ikke oppdatert", "advarsel", fs.feil));
  }

  function byggSkall(modus) {
    var konto = modus === "demo" ? { username: "demo@eksempel.invalid", name: "Demo" } : Auth.konto();
    tom(rot);
    rot.className = "app" + (modus === "demo" ? " er-demo" : "");

    var banner = modus === "demo" ? el("div", { class: "demo-banner", role: "note" },
      el("strong", null, "Demo – eksempeldata, ikke ekte klienter."),
      el("span", { class: "demo-banner-mer" }, " Endringer lagres bare i denne nettleseren. Ingen e-post sendes."),
      el("button", { type: "button", class: "demo-avslutt", onclick: function () { avslutt(null); } }, "Avslutt demo")) : null;

    // Sidenav (desktop)
    navKnapper = {};
    function navKnapp(s, klasse) {
      var b = el("button", { type: "button", class: klasse, onclick: function () { gaaTil(s.id); } }, ikon(s.ikon), el("span", null, s.kort && klasse === "bunn-knapp" ? s.kort : s.tittel));
      (navKnapper[s.id] = navKnapper[s.id] || []).push(b);
      return b;
    }
    var sidenav = el("nav", { class: "sidenav", "aria-label": "Hovedmeny" },
      el("div", { class: "sidenav-logo" }, el("img", { src: "/assets/logo-negativ.svg", alt: "Advokat Geir Frøholm AS", width: "500", height: "148" })),
      el("p", { class: "sidenav-app" }, "Timeføring"),
      el("button", { type: "button", class: "knapp messing sidenav-for", onclick: function () { hurtigforing(); } }, ikon("pluss"), "Før timer", el("kbd", { "aria-hidden": "true" }, "T")),
      el("button", { type: "button", class: "knapp sekundaer sidenav-utlegg", onclick: function () { hurtigforing({ type: "utlegg" }); } }, ikon("kamera"), "Nytt utlegg", el("kbd", { "aria-hidden": "true" }, "U")),
      el("ul", { class: "sidenav-liste" }, SEKSJONER.map(function (s) { return el("li", null, navKnapp(s, "nav-knapp")); })),
      el("div", { class: "sidenav-bunn" },
        el("p", { class: "sidenav-konto" }, el("small", null, modus === "demo" ? "Demo-modus" : "Innlogget som"), el("span", null, konto ? konto.username : "")),
        el("button", { type: "button", class: "nav-knapp", onclick: function () { avslutt(null); } }, ikon("ut"), el("span", null, modus === "demo" ? "Avslutt demo" : "Logg ut")),
        el("p", { class: "opphav opphav-sidenav" }, OPPHAV, el("br"), "Versjon " + VERSJON)));

    // Toppfelt
    tittelEl = el("h1", { class: "topp-tittel" });
    varselOmr = el("div", { class: "topp-varsler" });
    klokkeChip = el("button", { type: "button", class: "chip chip-klokke chip-knapp", hidden: true, onclick: function () { klokkeDialog(); } });
    var topp = el("header", { class: "topp" },
      el("img", { class: "topp-symbol", src: "/assets/symbol-negativ.svg", alt: "", width: "116", height: "116" }),
      tittelEl,
      el("div", { class: "topp-hoyre" }, klokkeChip, varselOmr,
        el("button", { type: "button", class: "knapp sekundaer topp-utlegg", onclick: function () { hurtigforing({ type: "utlegg" }); } }, ikon("kamera"), "Utlegg"),
        el("button", { type: "button", class: "knapp messing topp-for", onclick: function () { hurtigforing(); } }, ikon("pluss"), "Før timer")));

    hovedEl = el("main", { class: "hoved", id: "hoved", tabindex: "-1" });

    // Bunnmeny (mobil)
    var merKnapp = el("button", { type: "button", class: "bunn-knapp", "aria-haspopup": "dialog", onclick: visMerMeny }, ikon("mer"), el("span", null, "Mer"));
    ["oppdrag", "faktura", "rapport", "innst"].forEach(function (id) { (navKnapper[id] = navKnapper[id] || []).push(merKnapp); });
    var bunnmeny = el("nav", { class: "bunnmeny", "aria-label": "Hovedmeny (mobil)" },
      navKnapp(SEKSJONER[0], "bunn-knapp"),
      navKnapp(SEKSJONER[1], "bunn-knapp"),
      el("button", { type: "button", class: "bunn-for", "aria-label": "Ny føring", onclick: function () { hurtigforing(); } }, ikon("pluss")),
      navKnapp(SEKSJONER[2], "bunn-knapp"),
      merKnapp);

    toastOmr = el("div", { class: "toast-omr", "aria-live": "polite" });
    rot.appendChild(el("a", { class: "hopp", href: "#hoved" }, "Hopp til innhold"));
    if (banner) rot.appendChild(banner);
    rot.appendChild(el("div", { class: "ramme" }, sidenav, el("div", { class: "innhold" }, topp, hovedEl)));
    rot.appendChild(bunnmeny);
    rot.appendChild(toastOmr);

    klokkeLyttere = [function (k) {
      if (!k) { klokkeChip.hidden = true; return; }
      var s = Store.sak(k.sakId);
      klokkeChip.hidden = false;
      erstatt(klokkeChip, ikon("klokke"), klokkeTekst(Date.now() - k.start), s ? " · " + s.saksnr : "");
      klokkeChip.setAttribute("aria-label", "Stoppeklokke går: " + klokkeTekst(Date.now() - k.start) + (s ? " på sak " + s.saksnr : "") + ". Trykk for å stoppe.");
    }];
    oppdaterKlokkeVisning();
  }

  function visMerMeny() {
    var h;
    function valg(id) {
      var s = SEKSJONER.find(function (x) { return x.id === id; });
      return el("button", { type: "button", class: "mer-valg", onclick: function () { h.lukk(); gaaTil(id); } }, ikon(s.ikon), s.tittel);
    }
    h = aapneDialog({
      tittel: "Mer", klasse: "dialog-ark",
      innhold: el("div", { class: "mer-liste" }, valg("oppdrag"), valg("faktura"), valg("rapport"), valg("innst"),
        el("button", { type: "button", class: "mer-valg", onclick: function () { h.lukk(); avslutt(null); } }, ikon("ut"), erDemo() ? "Avslutt demo" : "Logg ut"),
        el("p", { class: "opphav opphav-mer" }, OPPHAV, el("br"), "Versjon " + VERSJON))
    });
  }

  // =====================================================================
  // Seksjon: Oversikt
  // =====================================================================
  function panel(tittel, innhold, ekstra) {
    return el("section", { class: "panel" + (ekstra && ekstra.klasse ? " " + ekstra.klasse : "") },
      el("div", { class: "panel-hode" }, el("h2", null, tittel), ekstra && ekstra.handling ? ekstra.handling : null),
      innhold);
  }

  function sumUfakturert() {
    var g = null;
    try { g = Store.grunnlag(); } catch (e) { console.error(e); }
    return g;
  }

  /**
   * Forrige planlagte sendedato hvis den ser ut til å ha uteblitt: sending er på,
   * datoen er passert (med to timers margin etter kl. 07), ingenting er arkivert i
   * Sendt/ siden, og det finnes usendte linjer datert før den dagen. Ellers null.
   */
  function uteblittSending() {
    var i = Store.innst();
    if (!i.sendingAktiv || !i.mottakerEpost) return null; // dekkes av egne varsler
    var forrige = Store.forrigeSending();
    var anker = i.rytme === "maaned" ? (i.rytmeFra || null) : (/^\d{4}-\d{2}-\d{2}$/.test(i.nesteSending || "") ? i.nesteSending : null);
    if (!anker || forrige < anker) return null;
    var idag = Store.idag();
    if (forrige > idag || (forrige === idag && new Date().getHours() < 9)) return null;
    var sist = sistSendtDato();
    if (sist && sist >= forrige) return null;
    var u = Store.ufakturerte();
    var gamle = u.timer.concat(u.utlegg).some(function (x) { return x.dato && x.dato < forrige; });
    return gamle ? forrige : null;
  }

  function sistSendtDato() {
    var b = Store.sendteBatcher()[0];
    return b ? b.sendt.slice(0, 10) : null;
  }

  /**
   * Det som er sendt til regnskap: sum eks. mva i år og totalt, per år og per sending.
   * Regnes fra de låste linjene i hver sendte batch (samme regler som faktureringsgrunnlaget).
   */
  function fakturertHistorikk() {
    var aar = Store.idag().slice(0, 4);
    var ut = { aar: aar, iAar: 0, iAarInkl: 0, antallIAar: 0, totalt: 0, totaltInkl: 0, perAar: {}, sendinger: [] };
    Store.sendteBatcher().forEach(function (b) {
      var l = Store.linjerForBatch(b.id);
      if (!l.timer.length && !l.utlegg.length) return;
      var g;
      try { g = Store.grunnlag(l); } catch (e) { console.error(e); return; }
      var d = b.sendt.slice(0, 10), y = d.slice(0, 4);
      ut.totalt += g.sum.grunnlag; ut.totaltInkl += g.sum.total;
      ut.perAar[y] = (ut.perAar[y] || 0) + g.sum.grunnlag;
      if (y === aar) { ut.iAar += g.sum.grunnlag; ut.iAarInkl += g.sum.total; ut.antallIAar++; }
      ut.sendinger.push({ dato: d, linjer: l.timer.length + l.utlegg.length, timer: g.sum.timer, grunnlag: g.sum.grunnlag, total: g.sum.total });
    });
    return ut;
  }

  function visOversikt() {
    var node = el("div", { class: "seksjon oversikt" });
    function oppdater() {
      var i = Store.innst();
      var g = sumUfakturert();
      var u = Store.ufakturerte();
      var alleTimer = u.timer.reduce(function (s, x) { return s + Number(x.timer || 0); }, 0);
      var ikkeFakt = u.timer.filter(function (x) { return x.fakturerbar === false; }).reduce(function (s, x) { return s + Number(x.timer || 0); }, 0);
      var aktiveSaker = Store.data().saker.filter(function (s) { return s.status !== "avsluttet"; }).length;

      // Periodelinje: fra forrige sending til neste
      var neste = Store.nesteSending();
      var periodeStart = Store.forrigeSending();
      var sist = sistSendtDato();
      var start = sist && sist < neste && sist >= Store.leggTilDager(periodeStart, -(i.rytme === "maaned" ? 31 : (i.intervallDager || 14))) ? sist : periodeStart;
      var lengde = Math.max(1, dagerMellom(start, neste));
      var gaatt = Math.min(lengde, Math.max(0, dagerMellom(start, Store.idag())));
      var andel = gaatt / lengde;

      var sendeTekst = i.sendingAktiv
        ? [el("span", { class: "hero-dato" }, dato(neste)), el("span", { class: "hero-ned" }, nedtelling(neste) + " · kl. 07:00")]
        : [el("span", { class: "hero-dato" }, "Av"), el("span", { class: "hero-ned" }, "Automatisk sending er slått av")];

      var mottaker = i.mottakerEpost
        ? el("p", { class: "hero-mottaker" }, "Til " + i.mottakerNavn + ", View")
        : el("button", { type: "button", class: "hero-mangler", onclick: function () { gaaTil("innst"); } }, ikon("advarsel"), "Mangler e-post til View – legg inn under Innstillinger");

      var hero = el("section", { class: "hero", "aria-label": "Sammendrag" },
        el("div", { class: "hero-belop" },
          etikett("Ufakturert"),
          el("p", { class: "hero-tall" }, g ? krHel(g.sum.grunnlag) : "–"),
          el("p", { class: "hero-under" }, g ? "eks. mva · " + kr(g.sum.total) + " inkl. mva" : "Faktureringsmodulen er ikke lastet")),
        el("div", { class: "hero-sending" },
          etikett("Neste sending til regnskap"),
          el("p", { class: "hero-neste" }, sendeTekst),
          el("div", { class: "periode", role: "img", "aria-label": "Perioden " + dato(start) + " til " + dato(neste) + ": " + gaatt + " av " + lengde + " dager er gått." },
            el("div", { class: "periode-spor" }, el("div", { class: "periode-fyll", style: "width:" + (andel * 100).toFixed(1) + "%" }),
              el("div", { class: "periode-idag", style: "left:" + (andel * 100).toFixed(1) + "%" })),
            el("div", { class: "periode-akse" }, el("span", null, dato(start)), el("span", null, dato(neste)))),
          mottaker));

      var nokkel = el("div", { class: "nokkeltall" },
        nokkeltall("Timer siden sist sending", t(alleTimer), ikkeFakt ? "herav " + t(ikkeFakt) + " ikke fakturerbart" : (u.timer.length + " føringer")),
        nokkeltall("Fakturerbart salær", g ? krHel(g.sum.salaer) : "–", g && g.sum.utlegg ? "+ " + kr(g.sum.utlegg) + " utlegg" : "eks. mva"),
        nokkeltall("Aktive saker", String(aktiveSaker), Store.data().kunder.length + " kunder"));

      // Fakturert: til fakturering nå, hittil i år og totalt
      var h = fakturertHistorikk();
      var antall = h.sendinger.length;
      var fakturert = el("div", { class: "nokkeltall" },
        nokkeltall("Til fakturering nå", g ? krHel(g.sum.grunnlag) : "–", g ? "eks. mva · sendes " + (i.sendingAktiv ? dato(neste) : "manuelt") : ""),
        nokkeltall("Fakturert hittil i " + h.aar, krHel(h.iAar), "eks. mva · " + h.antallIAar + (h.antallIAar === 1 ? " sending" : " sendinger")),
        nokkeltall("Fakturert totalt", krHel(h.totalt), "eks. mva · " + krHel(h.totaltInkl) + " inkl. mva"));
      var aarene = Object.keys(h.perAar).sort().reverse();
      var VIS = 6;
      var sendtListe = antall ? el("div", null,
        el("ul", { class: "sendinger" }, h.sendinger.slice(0, VIS).map(function (x) {
          return el("li", { class: "sending" },
            el("span", { class: "sending-dato" }, dato(x.dato)),
            el("span", { class: "sending-info" }, t(x.timer) + " · " + x.linjer + (x.linjer === 1 ? " linje" : " linjer")),
            el("strong", { class: "sending-belop" }, krHel(x.grunnlag)));
        })),
        antall > VIS ? el("p", { class: "sending-fot" }, "Viser de " + VIS + " siste av " + antall + " sendinger.") : null,
        aarene.length > 1 ? el("p", { class: "sending-fot" }, aarene.map(function (y) { return y + ": " + krHel(h.perAar[y]); }).join(" · ")) : null,
        el("p", { class: "sending-fot" }, "Beløp eks. mva. Filene ligger i OneDrive under Timeføring › Sendt."))
        : tomTilstand("Ingenting er sendt til regnskap ennå.");

      // Timer per sak denne perioden
      var perSak = {};
      u.timer.forEach(function (x) { perSak[x.sakId] = perSak[x.sakId] || { timer: 0, belop: 0 }; perSak[x.sakId].timer += Number(x.timer) || 0; if (x.fakturerbar !== false) perSak[x.sakId].belop += (Number(x.timer) || 0) * (Number(x.sats) || 0); });
      var rader = Object.keys(perSak).map(function (k) { return { sak: Store.sak(k), v: perSak[k] }; }).sort(function (a, b) { return b.v.timer - a.v.timer; });
      var maks = rader.reduce(function (m, r) { return Math.max(m, r.v.timer); }, 0) || 1;
      var stolper = rader.length ? el("ul", { class: "stolper" }, rader.map(function (r) {
        return el("li", { class: "stolpe" },
          el("div", { class: "stolpe-tekst" }, el("span", { class: "stolpe-nr" }, r.sak ? r.sak.saksnr : ""), el("span", { class: "stolpe-navn" }, r.sak ? r.sak.navn : "(ukjent sak)"), el("small", null, r.sak ? kundeNavn(r.sak.kundeId) : "")),
          el("div", { class: "stolpe-spor", "aria-hidden": "true" }, el("div", { class: "stolpe-fyll", style: "width:" + (r.v.timer / maks * 100).toFixed(1) + "%" })),
          el("div", { class: "stolpe-tall" }, el("strong", null, t(r.v.timer)), el("small", null, krHel(r.v.belop))));
      })) : tomTilstand("Ingen timer ført siden forrige sending.", "Før timer", function () { hurtigforing(); });

      // Utlegg som ikke er sendt
      var utleggNaa = u.utlegg.slice().sort(function (a, b) { return (b.dato + (b.opprettet || "")).localeCompare(a.dato + (a.opprettet || "")); });
      var utleggSum = utleggNaa.reduce(function (s0, x) { return s0 + (Number(x.belop) || 0); }, 0);
      var mangler = utleggNaa.filter(function (x) { return x.km == null && !(x.vedlegg || []).length; }).length;
      var nyttUtlegg = el("button", { type: "button", class: "knapp sekundaer liten", onclick: function () { hurtigforing({ type: "utlegg" }); } }, ikon("kamera", "ikon-liten"), "Nytt utlegg");
      var utleggInnhold = utleggNaa.length ? el("div", null,
        el("p", { class: "utlegg-sum" }, el("strong", null, kr(utleggSum)), " · " + utleggNaa.length + (utleggNaa.length === 1 ? " utlegg" : " utlegg") + " siden forrige sending" + (mangler ? " · " + mangler + " mangler kvittering" : "")),
        el("ul", { class: "linjer" }, utleggNaa.slice(0, 5).map(function (l) { return linjeRad(l, { visDato: true }); })),
        utleggNaa.length > 5 ? el("button", { type: "button", class: "knapp tekst", onclick: function () { gaaTil("timer"); } }, "Se alle " + utleggNaa.length + " utlegg") : null)
        : tomTilstand("Ingen utlegg siden forrige sending. Ta bilde av kvitteringen, så leser appen beløp og dato.", "Nytt utlegg", function () { hurtigforing({ type: "utlegg" }); });

      var hurtigrad = el("div", { class: "forside-handlinger" },
        el("button", { type: "button", class: "knapp messing", onclick: function () { hurtigforing(); } }, ikon("pluss"), "Før timer"),
        el("button", { type: "button", class: "knapp sekundaer", onclick: function () { hurtigforing({ type: "utlegg" }); } }, ikon("kamera"), "Nytt utlegg"));

      // Siste føringer (timer og utlegg)
      var siste = Store.data().timer.concat(Store.data().utlegg.filter(function (x) { return !x.timeId; })).sort(function (a, b) { return (b.dato + b.opprettet).localeCompare(a.dato + a.opprettet); }).slice(0, 6);
      var sisteListe = siste.length ? el("ul", { class: "linjer" }, siste.map(function (l) { return linjeRad(l, { visDato: true }); })) : tomTilstand("Ingen føringer ennå.", "Før timer", function () { hurtigforing(); });

      erstatt(node,
        hurtigrad,
        hero,
        nokkel,
        panel("Utlegg", utleggInnhold, { handling: nyttUtlegg }),
        fakturert,
        panel("Sendt til regnskap", sendtListe),
        el("div", { class: "to-kol" },
          panel("Timer per sak denne perioden", stolper),
          panel("Siste føringer", sisteListe, { handling: el("button", { type: "button", class: "knapp tekst", onclick: function () { gaaTil("timer"); } }, "Alle føringer") })));
    }
    oppdater();
    return { node: node, oppdater: oppdater };
  }

  function nokkeltall(etikettTekst, verdi, under) {
    return el("div", { class: "nokkel" }, el("p", { class: "nokkel-etikett" }, etikettTekst), el("p", { class: "nokkel-verdi" }, verdi), el("p", { class: "nokkel-under" }, under));
  }

  function tomTilstand(tekst, knappTekst, handling) {
    return el("div", { class: "tom-tilstand" }, el("p", null, tekst),
      knappTekst ? el("button", { type: "button", class: "knapp sekundaer", onclick: handling }, knappTekst) : null);
  }

  /**
   * En rad for en time- eller utleggslinje. Trykk for å endre (hvis ikke låst).
   * valg: { visDato, flytt (vis «Flytt»-knapp), velg: { valgte, vedEndring } (avkrysning), ny (marker raden) }
   */
  function linjeRad(l, valg) {
    valg = valg || {};
    var erUtlegg = l.belop !== undefined;
    var s = Store.sak(l.sakId);
    var last = Store.erLast(l);
    var velg = valg.velg && !last ? valg.velg : null;
    var innhold = [
      el("span", { class: "linje-hoved" },
        el("span", { class: "linje-klient" }, s ? kundeNavn(s.kundeId) : "(ukjent sak)"),
        el("span", { class: "linje-sak" }, valg.visDato ? el("span", { class: "linje-dato" }, dato(l.dato) + " · ") : null, s ? s.saksnr : "", el("span", { class: "linje-saknavn" }, s ? " " + s.navn : "")),
        el("span", { class: "linje-beskr" }, (erUtlegg ? "Utlegg: " : "") + (l.beskrivelse || "Uten beskrivelse")),
        erUtlegg && l.km == null ? ((l.vedlegg || []).length
          ? el("span", { class: "linje-kvitt" }, ikon("binders", "ikon-liten"), (l.vedlegg.length === 1 ? "Kvittering lagt ved" : l.vedlegg.length + " kvitteringer lagt ved"))
          : (last ? null : el("span", { class: "linje-kvitt mangler" }, ikon("advarsel", "ikon-liten"), "Mangler kvittering"))) : null),
      el("span", { class: "linje-meta" },
        el("span", { class: "linje-tall" }, erUtlegg ? kr(l.belop) : t(l.timer)),
        el("span", { class: "linje-status" }, last ? ikon("las", "ikon-liten") : null, statusChip(l)),
        !last && !velg ? el("span", { class: "linje-endre", "aria-hidden": "true" }, "Endre") : null)
    ];
    var hva = (erUtlegg ? "utlegg " + kr(l.belop) : "føring " + t(l.timer)) + ", " + (s ? kundeNavn(s.kundeId) + ", " + s.saksnr : "") + ", " + dato(l.dato);
    var klasse = "linje" + (valg.ny ? " er-ny" : "");
    if (last) return el("li", { class: klasse + " er-last", title: "Sendt til regnskap – låst. Kan ikke endres eller flyttes." }, innhold);
    if (velg) {
      var boks = el("input", { type: "checkbox", class: "linje-boks", checked: !!velg.valgte[l.id], "aria-label": "Velg " + hva });
      boks.addEventListener("change", function () { if (boks.checked) velg.valgte[l.id] = true; else delete velg.valgte[l.id]; velg.vedEndring(); });
      return el("li", { class: klasse }, el("label", { class: "linje-knapp linje-velg" }, boks, innhold));
    }
    return el("li", { class: klasse },
      el("button", { type: "button", class: "linje-knapp", onclick: function () { redigerLinje(l); }, "aria-label": "Endre " + hva }, innhold),
      valg.flytt ? el("button", { type: "button", class: "knapp sekundaer liten linje-flytt", onclick: function () { flyttDialog([l]); }, "aria-label": "Flytt " + hva + " til annen sak" }, "Flytt") : null);
  }

  // =====================================================================
  // Seksjon: Førte timer (liste over det som er ført – føring skjer i dialogen «Før timer»)
  // =====================================================================
  var timerFilter = { status: "ufakturert", sok: "", gruppering: "dato" };

  function visTimer() {
    var node = el("div", { class: "seksjon timer" });
    var listeOmr = el("div", { class: "foringsliste" });
    var sistOmr = el("div", { class: "sist-fort", hidden: true });
    var velgModus = false, valgte = {};

    function segment(navn, valgListe, verdi, vedEndring) {
      var id = uid("seg");
      var n = el("div", { class: "segment liten", role: "radiogroup", "aria-label": navn },
        valgListe.map(function (v) {
          return [el("input", { type: "radio", name: id, id: id + v[0], value: v[0], checked: verdi === v[0] }), el("label", { for: id + v[0] }, v[1])];
        }));
      n.addEventListener("change", function (e) { vedEndring(e.target.value); });
      return n;
    }
    var statusFilter = segment("Vis føringer", [["ufakturert", "Ikke sendt"], ["sendt", "Sendt (låst)"], ["alle", "Alle"]], timerFilter.status, function (v) { timerFilter.status = v; tegnListe(); });
    var gruppeFilter = segment("Vis per", [["dato", "Dato"], ["klient", "Klient"]], timerFilter.gruppering, function (v) { timerFilter.gruppering = v; tegnListe(); });
    var sokF = felt({ etikett: "Søk på klient, sak eller tekst", type: "search", verdi: timerFilter.sok, placeholder: "F.eks. klientnavn eller saksnr.", klasse: "felt-sok" });
    sokF.input.addEventListener("input", function () { timerFilter.sok = sokF.input.value; tegnListe(); });

    var velgKnapp = el("button", { type: "button", class: "knapp sekundaer liten", onclick: function () { settVelgModus(!velgModus); } }, "Velg flere");
    var velgAntall = el("strong", null, "");
    var flyttValgte = el("button", { type: "button", class: "knapp", onclick: function () {
      var d = Store.data();
      var linjer = d.timer.concat(d.utlegg).filter(function (l) { return valgte[l.id]; });
      flyttDialog(linjer, function () { settVelgModus(false); });
    } }, "Flytt valgte");
    var velgLinje = el("div", { class: "velg-linje", hidden: true, role: "region", "aria-label": "Valgte føringer" }, velgAntall,
      el("div", { class: "knapperad" }, flyttValgte, el("button", { type: "button", class: "knapp sekundaer", onclick: function () { settVelgModus(false); } }, "Avbryt")));
    function tegnVelgLinje() {
      var n = Object.keys(valgte).length;
      velgAntall.textContent = n ? n + " valgt" : "Kryss av føringene som skal flyttes";
      flyttValgte.disabled = !n;
    }
    function settVelgModus(paa) {
      velgModus = paa; valgte = {};
      velgLinje.hidden = !paa;
      velgKnapp.textContent = paa ? "Avslutt valg" : "Velg flere";
      tegnVelgLinje();
      tegnListe();
    }

    function tegnSist() {
      var d = Store.data();
      var l = sistFort ? (sistFort.utlegg ? d.utlegg : d.timer).find(function (x) { return x.id === sistFort.id; }) : null;
      if (!l) { sistOmr.hidden = true; tom(sistOmr); return; }
      sistOmr.hidden = false;
      erstatt(sistOmr, el("p", null, el("span", { class: "sist-etikett" }, "Sist ført: "), el("strong", null, linjeTekst(l)), " · " + dato(l.dato)),
        Store.erLast(l) ? null : el("div", { class: "knapperad" },
          el("button", { type: "button", class: "knapp sekundaer liten", onclick: function () { redigerLinje(l); } }, "Endre"),
          el("button", { type: "button", class: "knapp sekundaer liten", onclick: function () { flyttDialog([l]); } }, "Flytt til annen sak")));
    }

    function belop(l) { return l.belop !== undefined ? Number(l.belop) || 0 : (l.fakturerbar === false ? 0 : Number(l.timer) * Number(l.sats) || 0); }

    function tegnListe() {
      var d = Store.data();
      var q = timerFilter.sok.trim().toLowerCase();
      var linjer = d.timer.concat(d.utlegg).filter(function (l) {
        var last = Store.erLast(l);
        if (timerFilter.status === "ufakturert" && last) return false;
        if (timerFilter.status === "sendt" && !last) return false;
        if (q) {
          var s = Store.sak(l.sakId);
          var k = s ? Store.kunde(s.kundeId) : null;
          var hay = ((s ? s.saksnr + " " + s.navn + " " + kundeNavn(s.kundeId) + " " + (k ? k.kundenr : "") : "") + " " + (l.beskrivelse || "")).toLowerCase();
          if (hay.indexOf(q) < 0) return false;
        }
        return true;
      }).sort(function (a, b) { return (b.dato + (b.opprettet || "")).localeCompare(a.dato + (a.opprettet || "")); });

      // Valg som ikke lenger finnes i lista (flyttet, slettet, sendt) ryddes bort.
      var finnes = {};
      linjer.forEach(function (l) { if (!Store.erLast(l)) finnes[l.id] = true; });
      Object.keys(valgte).forEach(function (id) { if (!finnes[id]) delete valgte[id]; });
      tegnVelgLinje();
      tegnSist();

      if (!linjer.length) {
        erstatt(listeOmr, q ? tomTilstand("Ingen føringer passer søket.") :
          (timerFilter.status === "sendt" ? tomTilstand("Ingen sendte føringer ennå.") : tomTilstand("Ingen føringer som ikke er sendt.", "Før timer", function () { hurtigforing(); })));
        return;
      }
      var perKlient = timerFilter.gruppering === "klient";
      function rad(l) {
        return linjeRad(l, { visDato: perKlient, flytt: !velgModus, velg: velgModus ? { valgte: valgte, vedEndring: tegnVelgLinje } : null, ny: !!(sistFort && sistFort.id === l.id) });
      }
      function sumTekst(ls) {
        var sumT = ls.reduce(function (a, l) { return a + (l.timer ? Number(l.timer) : 0); }, 0);
        var sumKr = ls.reduce(function (a, l) { return a + belop(l); }, 0);
        return (sumT ? t(sumT) : "") + (perKlient && sumKr ? (sumT ? " · " : "") + krHel(sumKr) : "");
      }
      var grupper = [];
      if (perKlient) {
        var kart = {};
        linjer.forEach(function (l) {
          var s = Store.sak(l.sakId);
          var kid = s ? s.kundeId : "?";
          if (!kart[kid]) { kart[kid] = { tittel: s ? kundeNavn(s.kundeId) : "(ukjent sak)", linjer: [] }; grupper.push(kart[kid]); }
          kart[kid].linjer.push(l);
        });
        grupper.sort(function (a, b) { return a.tittel.localeCompare(b.tittel, "nb"); });
        grupper.forEach(function (g) {
          g.linjer.sort(function (a, b) {
            var sa = Store.sak(a.sakId), sb = Store.sak(b.sakId);
            var c = String(sa ? sa.saksnr : "").localeCompare(String(sb ? sb.saksnr : ""), "nb", { numeric: true });
            return c || (b.dato + (b.opprettet || "")).localeCompare(a.dato + (a.opprettet || ""));
          });
        });
      } else {
        linjer.forEach(function (l) {
          var g = grupper[grupper.length - 1];
          if (!g || g.dato !== l.dato) { g = { dato: l.dato, tittel: datoLang(l.dato), linjer: [] }; grupper.push(g); }
          g.linjer.push(l);
        });
        grupper = grupper.slice(0, 60);
      }
      erstatt(listeOmr, grupper.map(function (g) {
        return el("section", { class: "dag" + (perKlient ? " dag-klient" : "") },
          el("h3", { class: "dag-hode" }, el("span", null, g.tittel), el("span", { class: "dag-sum" }, sumTekst(g.linjer))),
          el("ul", { class: "linjer" }, g.linjer.map(rad)));
      }));
    }

    node.appendChild(el("section", { class: "panel panel-forte-topp" },
      el("div", { class: "forte-handlinger" },
        el("button", { type: "button", class: "knapp messing", onclick: function () { hurtigforing(); } }, ikon("pluss"), "Før timer"),
        el("button", { type: "button", class: "knapp sekundaer", onclick: function () { hurtigforing({ type: "utlegg" }); } }, ikon("kamera"), "Nytt utlegg"),
        el("button", { type: "button", class: "knapp sekundaer", onclick: function () { klokkeDialog(); } }, ikon("klokke"), "Stoppeklokke")),
      el("p", { class: "forte-hjelp" }, "Her ser du det som er ført. Trykk på en linje for å endre den, eller på «Flytt» hvis den er ført på feil klient eller sak. Linjer som er sendt til regnskap er låst."),
      sistOmr));
    node.appendChild(el("section", { class: "panel panel-liste" },
      el("div", { class: "panel-hode" }, el("h2", null, "Føringer"), el("div", { class: "liste-valg" }, statusFilter, el("div", { class: "liste-valg-gruppe" }, el("span", { class: "liste-valg-etikett" }, "Vis per"), gruppeFilter), velgKnapp)),
      sokF, velgLinje, listeOmr));

    tegnListe();
    return { node: node, oppdater: function () { tegnListe(); } };
  }

  // =====================================================================
  // Seksjon: Saker og kunder
  // =====================================================================
  var sakerFilter = { sok: "", visAvsluttede: false };

  function visSaker() {
    var node = el("div", { class: "seksjon saker" });
    var listeOmr = el("div", { class: "kundeliste" });
    var sokF = felt({ etikett: "Søk", type: "search", verdi: sakerFilter.sok, placeholder: "Klient, saksnr., org.nr. eller sak", klasse: "felt-sok" });
    sokF.input.addEventListener("input", function () { sakerFilter.sok = sokF.input.value; tegn(); });
    var avsl = bryter({ etikett: "Vis avsluttede saker", verdi: sakerFilter.visAvsluttede });
    avsl.input.addEventListener("change", function () { sakerFilter.visAvsluttede = avsl.input.checked; tegn(); });

    function ufaktPerSak() {
      var m = {};
      var u = Store.ufakturerte();
      u.timer.forEach(function (x) { m[x.sakId] = m[x.sakId] || { t: 0, b: 0 }; m[x.sakId].t += Number(x.timer) || 0; if (x.fakturerbar !== false) m[x.sakId].b += (Number(x.timer) || 0) * (Number(x.sats) || 0); });
      u.utlegg.forEach(function (x) { m[x.sakId] = m[x.sakId] || { t: 0, b: 0 }; m[x.sakId].b += Number(x.belop) || 0; });
      return m;
    }

    function tegn() {
      var d = Store.data();
      var q = sakerFilter.sok.trim().toLowerCase();
      var uf = ufaktPerSak();
      var kunder = d.kunder.slice().sort(function (a, b) { return String(a.navn).localeCompare(String(b.navn), "nb"); });
      var blokker = [];
      kunder.forEach(function (k) {
        var saker = d.saker.filter(function (s) { return s.kundeId === k.id && (sakerFilter.visAvsluttede || s.status !== "avsluttet"); })
          .sort(function (a, b) { return String(a.saksnr).localeCompare(String(b.saksnr), "nb", { numeric: true }); });
        var kundeTreff = !q || (k.navn + " " + (k.orgnr || "") + " " + k.kundenr + " " + (k.kontaktperson || "")).toLowerCase().indexOf(q) >= 0;
        var sakTreff = saker.filter(function (s) { return (s.saksnr + " " + s.navn + " " + (s.motpart || "")).toLowerCase().indexOf(q) >= 0; });
        if (!kundeTreff && !sakTreff.length) return;
        var vis = kundeTreff ? saker : sakTreff;
        blokker.push(el("section", { class: "kunde" },
          el("div", { class: "kunde-hode" },
            el("div", { class: "kunde-id" },
              el("p", { class: "kunde-nr" }, "Kundenr. " + k.kundenr),
              el("h3", null, k.navn),
              el("p", { class: "kunde-info" }, [k.orgnr ? "Org.nr. " + Brreg.formaterOrgnr(k.orgnr) : "Uten org.nr.", k.kontaktperson, k.fakturaEpost || k.epost].filter(Boolean).join(" · ")),
              k.fakturaadresse ? el("p", { class: "kunde-info" }, k.fakturaadresse) : el("p", { class: "kunde-info" }, chip("Mangler adresse", "advarsel"))),
            el("div", { class: "kunde-handling" },
              el("button", { type: "button", class: "knapp tekst", "aria-label": "Ny sak for " + k.navn, onclick: function () { sakDialog(null, k.id); } }, ikon("pluss", "ikon-liten"), "Ny sak"),
              el("button", { type: "button", class: "knapp tekst", "aria-label": "Rediger kunde " + k.navn, onclick: function () { kundeDialog(k); } }, ikon("rediger", "ikon-liten"), "Rediger kunde"))),
          vis.length ? el("ul", { class: "sakliste" }, vis.map(function (s) {
            var u = uf[s.id];
            return el("li", { class: "sak" + (s.status === "avsluttet" ? " avsluttet" : "") },
              el("button", { type: "button", class: "sak-knapp", onclick: function () { sakDialog(s); }, "aria-label": "Rediger sak " + s.saksnr + " " + s.navn },
                el("span", { class: "sak-nr" }, s.saksnr),
                el("span", { class: "sak-navn" }, s.navn, s.motpart ? el("small", null, "Motpart: " + s.motpart) : null),
                el("span", { class: "sak-pris" }, krHel(s.timepris) + "/t"),
                el("span", { class: "sak-uf" }, u ? el("span", null, t(u.t), el("small", null, krHel(u.b))) : el("small", null, "Ingenting ufakturert")),
                el("span", { class: "sak-status" }, s.status === "avsluttet" ? chip("Avsluttet", "noytral") : null)),
              s.status !== "avsluttet" ? el("button", { type: "button", class: "knapp sekundaer liten sak-for", onclick: function () { hurtigforing({ sakId: s.id }); }, "aria-label": "Før timer på " + s.saksnr }, ikon("pluss", "ikon-liten"), "Før") : null);
          })) : el("p", { class: "kunde-tom" }, "Ingen aktive saker.")));
      });
      if (!blokker.length) {
        erstatt(listeOmr, q ? tomTilstand("Ingen treff på «" + sakerFilter.sok + "».") :
          tomTilstand("Ingen kunder ennå. Start med en oppdragsbekreftelse – da opprettes kunde og sak samtidig.", "Ny oppdragsbekreftelse", function () { gaaTil("oppdrag"); }));
        return;
      }
      erstatt(listeOmr, blokker);
      var mangler = utenAdresse().length;
      adresseKnapp.hidden = !mangler;
      adresseKnapp.textContent = "Hent manglende adresser (" + mangler + ")";
    }

    // Kunder med org.nr., men uten fakturaadresse – kan hentes fra Brønnøysund.
    function utenAdresse() {
      return Store.data().kunder.filter(function (k) { return k.orgnr && Brreg.gyldigOrgnr(k.orgnr) && !String(k.fakturaadresse || "").trim(); });
    }
    var adresseKnapp = el("button", { type: "button", class: "knapp sekundaer", hidden: true, onclick: async function () {
      var liste = utenAdresse();
      if (!liste.length) return;
      adresseKnapp.disabled = true;
      var ok = 0, ingen = 0, feil = 0;
      for (var n = 0; n < liste.length; n++) {
        adresseKnapp.textContent = "Henter " + (n + 1) + " av " + liste.length + " …";
        try {
          var e = await Brreg.oppslag(liste[n].orgnr);
          if (e && e.fakturaadresse) { await Store.endreKunde(liste[n].id, { fakturaadresse: e.fakturaadresse }); ok++; }
          else ingen++;
        } catch (err) { feil++; }
      }
      adresseKnapp.disabled = false;
      tegn();
      toast(ok + " adresse" + (ok === 1 ? "" : "r") + " hentet fra Brønnøysund." + (ingen ? " " + ingen + " uten registrert adresse." : "") + (feil ? " " + feil + " feilet – prøv igjen." : ""), feil ? "feil" : "ok");
    } }, "Hent manglende adresser");

    node.appendChild(el("div", { class: "verktoy" },
      sokF, avsl,
      el("div", { class: "knapperad" },
        adresseKnapp,
        el("button", { type: "button", class: "knapp sekundaer", onclick: function () { kundeDialog(null); } }, "Ny kunde"),
        el("button", { type: "button", class: "knapp", onclick: function () { sakDialog(null); } }, "Ny sak"))));
    node.appendChild(listeOmr);
    tegn();
    return { node: node, oppdater: tegn };
  }

  // ---------- Brønnøysund-boks (gjenbrukes i kunde-dialog og oppdrag) ----------
  /**
   * Lager en statusboks for Brreg. o.hentFelt() -> { orgnr, navn }, o.fyll(enhet, fraForslag).
   * Returnerer { node, slaaOpp(auto) }.
   */
  function brregBoks(o) {
    var node = el("div", { class: "brreg", "aria-live": "polite" });
    var teller = 0;
    function vis() { erstatt.apply(null, [node].concat(Array.prototype.slice.call(arguments))); node.hidden = false; }
    function enhetVisning(e) {
      return el("div", { class: "brreg-enhet" + (e.advarsler.length ? " har-advarsel" : "") },
        el("p", { class: "brreg-tittel" }, ikon(e.advarsler.length ? "advarsel" : "sok", "ikon-liten"), "Brønnøysundregistrene"),
        el("p", { class: "brreg-navn" }, e.navn || "(uten navn)", e.orgform ? el("span", { class: "chip chip-noytral" }, e.orgform) : null, e.kilde === "underenhet" ? el("span", { class: "chip chip-noytral" }, "Underenhet") : null),
        el("p", { class: "brreg-detalj" }, "Org.nr. " + Brreg.formaterOrgnr(e.orgnr) + (e.orgformNavn ? " · " + e.orgformNavn : "")),
        e.postadresse && e.forretningsadresse && e.postadresse !== e.forretningsadresse
          ? [el("p", { class: "brreg-detalj" }, "Postadresse (brukt som fakturaadresse): " + e.postadresse),
             el("p", { class: "brreg-detalj" }, "Forretningsadresse: " + e.forretningsadresse)]
          : (e.fakturaadresse ? el("p", { class: "brreg-detalj" }, "Adresse: " + e.fakturaadresse) : el("p", { class: "brreg-detalj" }, "Ingen adresse registrert i Brønnøysund.")),
        e.advarsler.length ? el("ul", { class: "brreg-advarsler" }, e.advarsler.map(function (a) { return el("li", null, a); })) : null);
    }
    async function slaaOpp(auto) {
      var f = o.hentFelt();
      var nr = Brreg.vask(f.orgnr);
      var mitt = ++teller;
      if (nr) {
        if (!Brreg.gyldigOrgnr(nr)) {
          vis(el("p", { class: "brreg-feil" }, ikon("advarsel", "ikon-liten"), "Org.nr. " + f.orgnr + " er ikke gyldig – sjekk sifrene."));
          return;
        }
        vis(el("p", { class: "brreg-laster" }, "Slår opp org.nr. " + Brreg.formaterOrgnr(nr) + " i Brønnøysundregistrene …"));
        try {
          var e = await Brreg.oppslag(nr);
          if (mitt !== teller) return;
          if (!e) { vis(el("p", { class: "brreg-feil" }, "Fant ikke org.nr. " + Brreg.formaterOrgnr(nr) + " i Enhetsregisteret.")); return; }
          vis(enhetVisning(e));
          o.fyll(e, false);
        } catch (err) {
          if (mitt !== teller) return;
          vis(el("p", { class: "brreg-feil" }, ikon("advarsel", "ikon-liten"), feilTekst(err)));
        }
        return;
      }
      var navn = String(f.navn || "").replace(/\s*\((demo|eksempel)\)\s*$/i, "").trim();
      if (navn.length < 2) { if (!auto) vis(el("p", { class: "brreg-feil" }, "Skriv org.nr. eller firmanavn først.")); return; }
      vis(el("p", { class: "brreg-laster" }, "Søker etter «" + navn + "» i Brønnøysundregistrene …"));
      try {
        var treff = await Brreg.sok(navn, 5);
        if (mitt !== teller) return;
        if (!treff.length) { vis(el("p", { class: "brreg-feil" }, "Ingen treff på «" + navn + "». Fyll inn org.nr. manuelt om kunden er en virksomhet.")); return; }
        vis(el("p", { class: "brreg-tittel" }, ikon("sok", "ikon-liten"), "Velg riktig enhet fra Brønnøysundregistrene"),
          el("ul", { class: "brreg-forslag" }, treff.map(function (e) {
            return el("li", null, el("button", { type: "button", class: "brreg-valg", onclick: function () { vis(enhetVisning(e)); o.fyll(e, true); } },
              el("strong", null, e.navn), el("span", null, Brreg.formaterOrgnr(e.orgnr) + (e.orgform ? " · " + e.orgform : "") + (e.fakturaadresse ? " · " + e.fakturaadresse : "")),
              e.advarsler.length ? el("span", { class: "brreg-varsel" }, e.advarsler.join(" ")) : null));
          })));
      } catch (err2) {
        if (mitt !== teller) return;
        vis(el("p", { class: "brreg-feil" }, ikon("advarsel", "ikon-liten"), feilTekst(err2)));
      }
    }
    node.hidden = true;
    return {
      node: node, slaaOpp: slaaOpp,
      velg: function (e) { teller++; vis(enhetVisning(e)); o.fyll(e, true); },
      nullstill: function () { teller++; tom(node); node.hidden = true; }
    };
  }

  /**
   * Søk mens du skriver: viser treff fra Enhetsregisteret under navnefeltet.
   * Velges et treff, kalles velg(enhet). Tastatur: pil opp/ned, Enter, Esc.
   * Skrives 9 siffer i navnefeltet, slås org.nr. opp direkte.
   */
  function brregAutofullfor(input, velg) {
    var liste = el("ul", { class: "ac-liste", role: "listbox", id: uid("ac") });
    liste.hidden = true;
    var treff = [], aktiv = -1, tidtaker = null, teller = 0, sistSok = "";
    input.setAttribute("role", "combobox");
    input.setAttribute("aria-autocomplete", "list");
    input.setAttribute("aria-expanded", "false");
    input.setAttribute("aria-controls", liste.id);
    function lukk() { liste.hidden = true; aktiv = -1; input.setAttribute("aria-expanded", "false"); input.removeAttribute("aria-activedescendant"); }
    function marker(i) {
      aktiv = i;
      Array.prototype.forEach.call(liste.children, function (li, n) { li.classList.toggle("aktiv", n === i); li.setAttribute("aria-selected", n === i ? "true" : "false"); });
      if (i >= 0 && liste.children[i]) { input.setAttribute("aria-activedescendant", liste.children[i].id); liste.children[i].scrollIntoView({ block: "nearest" }); }
    }
    function velgNr(i) { var e = treff[i]; if (!e) return; lukk(); sistSok = penNavn(e.navn); velg(e); }
    function tegn(melding) {
      tom(liste);
      if (melding) {
        liste.appendChild(el("li", { class: "ac-melding", role: "presentation" }, melding));
      } else {
        treff.forEach(function (e, n) {
          var sted = (e.forretningsadresse || e.postadresse || "").split(", ").slice(-1)[0];
          var li = el("li", { id: liste.id + "-" + n, role: "option", class: "ac-valg", "aria-selected": "false" },
            el("strong", null, penNavn(e.navn)),
            el("span", null, [Brreg.formaterOrgnr(e.orgnr), e.orgform, sted].filter(Boolean).join(" · ")),
            e.advarsler.length ? el("span", { class: "ac-varsel" }, e.advarsler[0]) : null);
          li.addEventListener("mousedown", function (ev) { ev.preventDefault(); velgNr(n); });
          liste.appendChild(li);
        });
      }
      liste.hidden = false;
      input.setAttribute("aria-expanded", "true");
      aktiv = -1;
    }
    async function sok(q) {
      var mitt = ++teller;
      try {
        var nr = Brreg.vask(q);
        var res;
        if (/^\d{9}$/.test(q.replace(/\s/g, ""))) {
          if (!Brreg.gyldigOrgnr(nr)) { treff = []; tegn("Ugyldig org.nr."); return; }
          var en = await Brreg.oppslag(nr);
          res = en ? [en] : [];
        } else {
          res = await Brreg.sok(q, 8);
        }
        if (mitt !== teller || document.activeElement !== input) return;
        treff = res;
        if (!treff.length) tegn("Ingen treff i Brønnøysund. Privatpersoner finnes ikke der, så fyll inn adressen selv.");
        else tegn();
      } catch (err) {
        if (mitt !== teller) return;
        treff = []; tegn("Fikk ikke kontakt med Brønnøysund. Fyll inn manuelt.");
      }
    }
    input.addEventListener("input", function () {
      clearTimeout(tidtaker);
      var q = input.value.replace(/\s*\((demo|eksempel)\)\s*$/i, "").trim();
      if (q.length < 3 || q === sistSok) { teller++; lukk(); return; }
      tidtaker = setTimeout(function () { sok(q); }, 300);
    });
    input.addEventListener("keydown", function (e) {
      if (liste.hidden || !treff.length) { if (e.key === "Escape" && !liste.hidden) { e.preventDefault(); e.stopPropagation(); lukk(); } return; }
      if (e.key === "ArrowDown") { e.preventDefault(); marker(Math.min(treff.length - 1, aktiv + 1)); }
      else if (e.key === "ArrowUp") { e.preventDefault(); marker(Math.max(0, aktiv - 1)); }
      else if (e.key === "Enter" && aktiv >= 0) { e.preventDefault(); velgNr(aktiv); }
      else if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); lukk(); }
    });
    input.addEventListener("blur", function () { teller++; clearTimeout(tidtaker); setTimeout(lukk, 120); });
    return { liste: liste };
  }

  /** Legger autofullfør-lista rett under input i et felt (fra felt()). */
  function medAutofullfor(feltEl, velg) {
    var ac = brregAutofullfor(feltEl.input, velg);
    var omslag = el("div", { class: "ac" });
    feltEl.input.parentNode.insertBefore(omslag, feltEl.input);
    omslag.appendChild(feltEl.input);
    omslag.appendChild(ac.liste);
    if (!feltEl.querySelector(".felt-hint")) {
      var hint = el("p", { class: "felt-hint" }, "Skriv firmanavn eller org.nr., så søkes Brønnøysund automatisk.");
      omslag.insertAdjacentElement("afterend", hint);
    }
    return feltEl;
  }

  function penNavn(n) {
    if (window.Oppdrag && typeof window.Oppdrag.normaliserNavn === "function") return window.Oppdrag.normaliserNavn(n);
    return n;
  }

  // ---------- Kunde-dialog ----------
  function kundeDialog(k) {
    var ny = !k;
    k = k || { kundenr: Store.nesteKundenr() };
    var f = {
      navn: felt({ etikett: "Navn", verdi: k.navn, paakrevd: true }),
      orgnr: felt({ etikett: "Org.nr.", verdi: k.orgnr, inputmode: "numeric", placeholder: "9 siffer" }),
      kundenr: felt({ etikett: "Kundenr.", verdi: k.kundenr, inputmode: "numeric", paakrevd: true }),
      kontaktperson: felt({ etikett: "Kontaktperson", verdi: k.kontaktperson }),
      epost: felt({ etikett: "E-post", type: "email", verdi: k.epost }),
      telefon: felt({ etikett: "Telefon", type: "tel", verdi: k.telefon }),
      fakturaadresse: felt({ etikett: "Fakturaadresse", type: "textarea", rader: 2, verdi: k.fakturaadresse }),
      fakturaEpost: felt({ etikett: "Faktura e-post", type: "email", verdi: k.fakturaEpost }),
      fakturaMerkes: felt({ etikett: "Faktura merkes", verdi: k.fakturaMerkes })
    };
    var bb = brregBoks({
      hentFelt: function () { return { orgnr: f.orgnr.input.value, navn: f.navn.input.value }; },
      fyll: function (e, valgt) {
        if (e.orgnr) f.orgnr.input.value = e.orgnr;
        if (e.navn && (valgt || !f.navn.input.value.trim() || true)) f.navn.input.value = penNavn(e.navn);
        if (e.fakturaadresse && (valgt || !f.fakturaadresse.input.value.trim())) f.fakturaadresse.input.value = e.fakturaadresse;
      }
    });
    var hent = el("button", { type: "button", class: "knapp sekundaer liten", onclick: function () { bb.slaaOpp(false); } }, "Hent fra Brønnøysund");
    medAutofullfor(f.navn, function (e) { bb.velg(e); });
    f.orgnr.input.addEventListener("change", function () { if (Brreg.gyldigOrgnr(f.orgnr.input.value)) bb.slaaOpp(true); });
    var form = el("form", { class: "skjema", novalidate: true },
      el("div", { class: "grid-2" }, f.navn, el("div", { class: "felt-med-knapp" }, f.orgnr, hent)),
      bb.node,
      el("div", { class: "grid-3" }, f.kundenr, f.kontaktperson, f.telefon),
      el("div", { class: "grid-2" }, f.epost, f.fakturaEpost),
      el("div", { class: "grid-2" }, f.fakturaadresse, f.fakturaMerkes));
    var lagre = el("button", { type: "submit", class: "knapp" }, ny ? "Opprett kunde" : "Lagre kunde");
    form.appendChild(el("div", { class: "knapperad" }, lagre));
    var h = aapneDialog({ tittel: ny ? "Ny kunde" : "Rediger kunde", innhold: form, klasse: "bred", fokus: "input" });
    form.addEventListener("submit", async function (e) {
      e.preventDefault();
      Object.keys(f).forEach(function (n) { f[n].settFeil(""); });
      var v = {};
      Object.keys(f).forEach(function (n) { v[n] = f[n].input.value.trim(); });
      if (!v.navn) { f.navn.settFeil("Skriv navnet på kunden."); f.navn.input.focus(); return; }
      if (v.orgnr && !Brreg.gyldigOrgnr(v.orgnr)) { f.orgnr.settFeil("Org.nr. er ikke gyldig."); f.orgnr.input.focus(); return; }
      if (Store.kundenrFinnes(v.kundenr, ny ? null : k.id)) { f.kundenr.settFeil("Kundenr. er allerede i bruk."); f.kundenr.input.focus(); return; }
      if (ny) {
        var finnes = Store.finnKunde({ orgnr: v.orgnr, navn: v.navn });
        if (finnes) { f[finnes.grunn === "orgnr" ? "orgnr" : "navn"].settFeil("Kunden finnes allerede (kundenr. " + finnes.kunde.kundenr + ")."); return; }
      }
      lagre.disabled = true;
      try {
        if (ny) await Store.opprettKunde(v); else await Store.endreKunde(k.id, v);
        h.lukk();
        toast(ny ? "Kunden er opprettet." : "Kunden er lagret.", "ok");
      } catch (err) { toast(feilTekst(err), "feil"); }
      finally { lagre.disabled = false; }
    });
  }

  // ---------- Sak-dialog ----------
  function sakDialog(s, kundeId, vedOpprettet) {
    var ny = !s;
    var kunder = Store.data().kunder.slice().sort(function (a, b) { return String(a.navn).localeCompare(String(b.navn), "nb"); });
    if (!kunder.length) { toast("Opprett en kunde først.", "info"); kundeDialog(null); return; }
    s = s || { saksnr: Store.nesteSaksnr(), kundeId: kundeId || "", ansvarligAdvokat: "Geir Frøholm", saksbehandler: "Geir Frøholm", timepris: "", status: "aktiv" };
    var f = {
      kundeId: felt({ etikett: "Kunde", type: "select", verdi: s.kundeId, paakrevd: true, valg: [{ verdi: "", tekst: "Velg kunde" }].concat(kunder.map(function (k) { return { verdi: k.id, tekst: k.kundenr + " · " + k.navn }; })) }),
      saksnr: felt({ etikett: "Saksnr.", verdi: s.saksnr, paakrevd: true, hint: ny ? "Neste ledige er foreslått." : null }),
      navn: felt({ etikett: "Sakens navn", verdi: s.navn, paakrevd: true }),
      timepris: felt({ etikett: "Timepris (kr eks. mva)", verdi: s.timepris, inputmode: "decimal", paakrevd: true }),
      motpart: felt({ etikett: "Motpart", verdi: s.motpart }),
      ansvarligAdvokat: felt({ etikett: "Ansvarlig advokat", verdi: s.ansvarligAdvokat }),
      saksbehandler: felt({ etikett: "Saksbehandler", verdi: s.saksbehandler }),
      faktureringsrutiner: felt({ etikett: "Faktureringsrutiner", verdi: s.faktureringsrutiner }),
      betalingsbetingelser: felt({ etikett: "Betalingsbetingelser", verdi: s.betalingsbetingelser }),
      salaerberegning: felt({ etikett: "Salærberegning", type: "textarea", rader: 3, verdi: s.salaerberegning }),
      status: felt({ etikett: "Status", type: "select", verdi: s.status || "aktiv", valg: [{ verdi: "aktiv", tekst: "Aktiv" }, { verdi: "avsluttet", tekst: "Avsluttet" }] })
    };
    var sakPrisVarsel = el("p", { class: "felt-varsel", "aria-live": "polite" });
    f.timepris.appendChild(sakPrisVarsel);
    function sjekkSakPris() { sakPrisVarsel.textContent = prisUvanlig(tolkBelop(f.timepris.input.value)) ? prisVarselTekst() : ""; }
    f.timepris.input.addEventListener("input", sjekkSakPris);
    sjekkSakPris();
    var form = el("form", { class: "skjema", novalidate: true },
      el("div", { class: "grid-2" }, f.kundeId, f.saksnr),
      f.navn,
      el("div", { class: "grid-2" }, f.timepris, f.motpart),
      el("div", { class: "grid-2" }, f.ansvarligAdvokat, f.saksbehandler),
      el("div", { class: "grid-2" }, f.faktureringsrutiner, f.betalingsbetingelser),
      f.salaerberegning,
      ny ? null : f.status);
    var lagre = el("button", { type: "submit", class: "knapp" }, ny ? "Opprett sak" : "Lagre sak");
    form.appendChild(el("div", { class: "knapperad" }, lagre));
    var h = aapneDialog({ tittel: ny ? "Ny sak" : "Rediger sak " + s.saksnr, innhold: form, klasse: "bred" });
    (ny && !kundeId ? f.kundeId.input : f.navn.input).focus();
    form.addEventListener("submit", async function (e) {
      e.preventDefault();
      Object.keys(f).forEach(function (n) { f[n].settFeil(""); });
      var v = {};
      Object.keys(f).forEach(function (n) { v[n] = f[n].input.value.trim(); });
      var feil = false;
      if (!v.kundeId) { f.kundeId.settFeil("Velg kunde."); feil = true; }
      if (!/^\d+\/\d{4}$/.test(v.saksnr.replace(/\s/g, ""))) { f.saksnr.settFeil("Skriv saksnr. som N/ÅÅÅÅ, f.eks. " + Store.nesteSaksnr() + "."); feil = true; }
      else if (Store.saksnrFinnes(v.saksnr, ny ? null : s.id)) { f.saksnr.settFeil("Saksnr. finnes allerede. Neste ledige er " + Store.nesteSaksnr() + "."); feil = true; }
      if (!v.navn) { f.navn.settFeil("Skriv sakens navn."); feil = true; }
      var pris = tolkBelop(v.timepris);
      if (!isFinite(pris) || pris <= 0) { f.timepris.settFeil("Fyll inn timepris, f.eks. 2 690."); feil = true; }
      if (feil) { var x = form.querySelector("[aria-invalid=true]"); if (x) x.focus(); return; }
      if (prisUvanlig(pris) && (ny || Number(s.timepris) !== pris)) {
        var ok = await bekreft({ tittel: "Uvanlig timepris", tekst: "Timeprisen er " + krHel(pris) + ". " + prisVarselTekst() + " Er det riktig?", ok: "Ja, lagre", avbryt: "Rett timeprisen" });
        if (!ok) { f.timepris.input.focus(); f.timepris.input.select(); return; }
      }
      v.timepris = pris;
      lagre.disabled = true;
      try {
        var opprettet = null;
        if (ny) { v.kilde = "manuell"; opprettet = await Store.opprettSak(v); } else await Store.endreSak(s.id, v);
        h.lukk();
        if (opprettet && vedOpprettet) vedOpprettet(opprettet);
        toast(ny ? "Sak " + v.saksnr + " er opprettet." : "Saken er lagret.", "ok");
      } catch (err) { toast(feilTekst(err), "feil"); }
      finally { lagre.disabled = false; }
    });
  }

  // =====================================================================
  // Seksjon: Ny oppdragsbekreftelse
  // =====================================================================
  var oppdragTekst = "";

  function visOppdrag() {
    var node = el("div", { class: "seksjon oppdrag" });
    var skjemaOmr = el("div", { class: "oppdrag-skjema" });

    var tekstF = felt({ etikett: "Lim inn teksten fra oppdragsbekreftelsen", type: "textarea", rader: 9, verdi: oppdragTekst, placeholder: "Merk alt i Word-dokumentet (Ctrl/Cmd + A), kopier og lim inn her." });
    tekstF.input.spellcheck = false;
    tekstF.input.addEventListener("input", function () { oppdragTekst = tekstF.input.value; });
    tekstF.input.addEventListener("paste", function () { setTimeout(function () { oppdragTekst = tekstF.input.value; tolk(); }, 0); });

    var filInput = el("input", { type: "file", id: uid("fil"), accept: ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document", class: "skjult-fil" });
    var slipp = el("label", { class: "slipp", for: filInput.id },
      ikon("oppdrag", "slipp-ikon"),
      el("span", { class: "slipp-hoved" }, "Slipp Word-fila her"),
      el("span", { class: "slipp-under" }, "eller klikk for å velge en .docx"));
    filInput.addEventListener("change", function () { if (filInput.files[0]) lesFil(filInput.files[0]); filInput.value = ""; });
    ["dragenter", "dragover"].forEach(function (h) { slipp.addEventListener(h, function (e) { e.preventDefault(); slipp.classList.add("over"); }); });
    ["dragleave", "drop"].forEach(function (h) { slipp.addEventListener(h, function (e) { e.preventDefault(); slipp.classList.remove("over"); }); });
    slipp.addEventListener("drop", function (e) { var fl = e.dataTransfer && e.dataTransfer.files[0]; if (fl) lesFil(fl); });

    var tolkKnapp = el("button", { type: "button", class: "knapp", onclick: function () { tolk(); } }, "Tolk teksten");

    async function lesFil(fil) {
      if (!/\.docx$/i.test(fil.name)) { toast("Velg en Word-fil (.docx). Eldre .doc-filer må lagres som .docx først.", "feil"); return; }
      if (fil.size > 15 * 1024 * 1024) { toast("Fila er for stor (maks 15 MB).", "feil"); return; }
      erstatt(skjemaOmr, el("p", { class: "laster" }, "Leser " + fil.name + " …"));
      try {
        var buf = await fil.arrayBuffer();
        var res = await window.Oppdrag.fraDocx(buf);
        byggSkjema(res, fil.name);
      } catch (e) {
        console.error(e);
        erstatt(skjemaOmr, el("p", { class: "melding feil" }, "Klarte ikke å lese fila: " + feilTekst(e) + " Prøv å lime inn teksten i stedet."));
      }
    }

    function tolk() {
      var tekst = tekstF.input.value;
      if (!tekst.trim()) { tekstF.settFeil("Lim inn teksten først."); tekstF.input.focus(); return; }
      tekstF.settFeil("");
      if (!window.Oppdrag) { toast("Tolkemodulen er ikke lastet.", "feil"); return; }
      try { byggSkjema(window.Oppdrag.fraTekst(tekst), null); }
      catch (e) { console.error(e); toast("Kunne ikke tolke teksten: " + feilTekst(e), "feil"); }
    }

    function byggSkjema(res, filnavn) {
      var k = res.kunde || {}, s = res.sak || {};
      var advarsler = (res.advarsler || []).slice();
      var forslag = Array.isArray(res.forslagTimepris) ? res.forslagTimepris.filter(function (x) { return isFinite(Number(x)); }) : [];
      var match = Store.finnKunde({ orgnr: k.orgnr, navn: k.navn });
      var brukEksisterende = !!match;

      // Saksnummer: bruk fra dokumentet om ledig, ellers neste ledige
      var aar = String(new Date().getFullYear());
      var saksnr = (s.saksnr || "").replace(/\s/g, "");
      var saksnrMerknad = "Neste ledige saksnr. er foreslått.";
      if (saksnr && /^\d+\/\d{4}$/.test(saksnr) && !Store.saksnrFinnes(saksnr)) saksnrMerknad = "Hentet fra oppdragsbekreftelsen.";
      else {
        if (saksnr && Store.saksnrFinnes(saksnr)) advarsler.push("Saksnr. " + saksnr + " i dokumentet er allerede i bruk – " + Store.nesteSaksnr(aar) + " er foreslått i stedet.");
        saksnr = Store.nesteSaksnr(aar);
      }

      var f = {
        navn: felt({ etikett: "Klient", verdi: k.navn, paakrevd: true }),
        orgnr: felt({ etikett: "Org.nr.", verdi: k.orgnr, inputmode: "numeric", placeholder: "9 siffer" }),
        kundenr: felt({ etikett: "Kundenr.", verdi: Store.nesteKundenr(), inputmode: "numeric", hint: "Tildeles automatisk." }),
        kontaktperson: felt({ etikett: "Kontaktperson", verdi: k.kontaktperson }),
        epost: felt({ etikett: "E-post", type: "email", verdi: k.epost }),
        telefon: felt({ etikett: "Telefon", type: "tel", verdi: k.telefon }),
        fakturaadresse: felt({ etikett: "Fakturaadresse", type: "textarea", rader: 2, verdi: k.fakturaadresse }),
        fakturaEpost: felt({ etikett: "Faktura e-post", type: "email", verdi: k.fakturaEpost }),
        fakturaMerkes: felt({ etikett: "Faktura merkes", verdi: k.fakturaMerkes })
      };
      var sf = {
        saksnr: felt({ etikett: "Saksnr.", verdi: saksnr, paakrevd: true, hint: saksnrMerknad }),
        navn: felt({ etikett: "Sakens navn", verdi: s.navn, paakrevd: true }),
        timepris: felt({ etikett: "Timepris (kr eks. mva)", verdi: s.timepris != null ? String(s.timepris) : "", inputmode: "decimal", paakrevd: true }),
        motpart: felt({ etikett: "Motpart", verdi: s.motpart }),
        ansvarligAdvokat: felt({ etikett: "Ansvarlig advokat", verdi: s.ansvarligAdvokat || "Geir Frøholm" }),
        saksbehandler: felt({ etikett: "Saksbehandler", verdi: s.saksbehandler || "Geir Frøholm" }),
        faktureringsrutiner: felt({ etikett: "Faktureringsrutiner", verdi: s.faktureringsrutiner }),
        betalingsbetingelser: felt({ etikett: "Betalingsbetingelser", verdi: s.betalingsbetingelser }),
        salaerberegning: felt({ etikett: "Salærberegning", type: "textarea", rader: 3, verdi: s.salaerberegning })
      };

      // Timepris-sjekk live
      var prisVarsel = el("p", { class: "felt-varsel", "aria-live": "polite" });
      function sjekkPris() {
        var p = tolkBelop(sf.timepris.input.value);
        prisVarsel.textContent = prisUvanlig(p) ? prisVarselTekst() : "";
      }
      sf.timepris.input.addEventListener("input", sjekkPris);
      sf.timepris.appendChild(prisVarsel);
      sjekkPris();

      // Eksisterende kunde
      var kundeValg = el("div", { class: "kundevalg" });
      var kundeFelter = el("div", { class: "kunde-felter" });
      function tegnKundevalg() {
        var m = Store.finnKunde({ orgnr: f.orgnr.input.value, navn: f.navn.input.value });
        if (m && (!match || match.kunde.id !== m.kunde.id)) { match = m; brukEksisterende = true; }
        if (!m && match && !brukEksisterende) match = null;
        tom(kundeValg);
        if (!match) { kundeFelter.hidden = false; kundeValg.hidden = true; return; }
        kundeValg.hidden = false;
        var rid = uid("kv");
        kundeValg.appendChild(el("p", { class: "kundevalg-tittel" }, ikon("saker", "ikon-liten"),
          "Kunden finnes allerede: ", el("strong", null, match.kunde.navn), " (kundenr. " + match.kunde.kundenr + ", gjenkjent på " + (match.grunn === "orgnr" ? "org.nr." : "navn") + ")"));
        var r1 = el("input", { type: "radio", name: rid, id: rid + "a", checked: brukEksisterende });
        var r2 = el("input", { type: "radio", name: rid, id: rid + "b", checked: !brukEksisterende });
        r1.addEventListener("change", function () { brukEksisterende = true; oppdaterKunde(); });
        r2.addEventListener("change", function () { brukEksisterende = false; oppdaterKunde(); });
        kundeValg.appendChild(el("div", { class: "radio-gruppe", role: "radiogroup", "aria-label": "Kunde for saken" },
          el("div", { class: "radio" }, r1, el("label", { for: rid + "a" }, "Knytt saken til eksisterende kunde")),
          el("div", { class: "radio" }, r2, el("label", { for: rid + "b" }, "Opprett ny kunde likevel"))));
        oppdaterKunde();
      }
      function oppdaterKunde() {
        kundeFelter.hidden = !!(match && brukEksisterende);
        lagreKnapp.textContent = match && brukEksisterende ? "Opprett sak hos " + match.kunde.navn : "Opprett kunde og sak";
      }

      var bb = brregBoks({
        hentFelt: function () { return { orgnr: f.orgnr.input.value, navn: f.navn.input.value }; },
        fyll: function (e, valgt) {
          if (e.orgnr) f.orgnr.input.value = e.orgnr;
          if (e.navn) f.navn.input.value = penNavn(e.navn);
          if (e.fakturaadresse && (valgt || !f.fakturaadresse.input.value.trim())) f.fakturaadresse.input.value = e.fakturaadresse;
          tegnKundevalg();
        }
      });
      var hent = el("button", { type: "button", class: "knapp sekundaer liten", onclick: function () { bb.slaaOpp(false); } }, "Hent fra Brønnøysund");
      f.orgnr.input.addEventListener("change", function () { tegnKundevalg(); if (Brreg.gyldigOrgnr(f.orgnr.input.value)) bb.slaaOpp(true); });
      f.navn.input.addEventListener("change", tegnKundevalg);
      medAutofullfor(f.navn, function (e) { bb.velg(e); });

      kundeFelter.appendChild(el("div", { class: "grid-3" }, f.kundenr, f.kontaktperson, f.telefon));
      kundeFelter.appendChild(el("div", { class: "grid-2" }, f.epost, f.fakturaEpost));
      kundeFelter.appendChild(el("div", { class: "grid-2" }, f.fakturaadresse, f.fakturaMerkes));

      var lagreKnapp = el("button", { type: "submit", class: "knapp" }, "Opprett kunde og sak");
      var avbryt = el("button", { type: "button", class: "knapp tekst", onclick: function () { tom(skjemaOmr); tekstF.input.focus(); } }, "Forkast");

      var form = el("form", { class: "skjema oppdrag-form", novalidate: true },
        el("div", { class: "oppdrag-kilde" }, etikett("Tolket fra " + (filnavn ? "«" + filnavn + "»" : "innlimt tekst"))),
        advarsler.length ? el("div", { class: "melding advarsel", role: "status" },
          el("p", { class: "melding-tittel" }, ikon("advarsel", "ikon-liten"), advarsler.length === 1 ? "Sjekk dette før du lagrer" : "Sjekk disse " + advarsler.length + " punktene før du lagrer"),
          el("ul", null, advarsler.map(function (a) { return el("li", null, a); })),
          forslag.length ? el("div", { class: "forslag" }, el("span", null, "Mente du:"),
            forslag.map(function (x) {
              return el("button", { type: "button", class: "knapp sekundaer liten", onclick: function () {
                sf.timepris.input.value = String(x); sjekkPris(); sf.timepris.input.focus();
                toast("Timepris satt til " + krHel(x) + ".", "ok");
              } }, "Bruk " + krHel(x));
            })) : null) : null,
        el("fieldset", { class: "gruppe" }, el("legend", null, "Kunde"),
          el("div", { class: "grid-2" }, f.navn, el("div", { class: "felt-med-knapp" }, f.orgnr, hent)),
          bb.node, kundeValg, kundeFelter),
        el("fieldset", { class: "gruppe" }, el("legend", null, "Sak"),
          el("div", { class: "grid-3" }, sf.saksnr, sf.timepris, sf.motpart),
          sf.navn,
          el("div", { class: "grid-2" }, sf.ansvarligAdvokat, sf.saksbehandler),
          el("div", { class: "grid-2" }, sf.faktureringsrutiner, sf.betalingsbetingelser),
          sf.salaerberegning),
        el("div", { class: "knapperad" }, lagreKnapp, avbryt));

      form.addEventListener("submit", async function (e) {
        e.preventDefault();
        [f, sf].forEach(function (g) { Object.keys(g).forEach(function (n) { g[n].settFeil(""); }); });
        var kv = {}, sv = {};
        Object.keys(f).forEach(function (n) { kv[n] = f[n].input.value.trim(); });
        Object.keys(sf).forEach(function (n) { sv[n] = sf[n].input.value.trim(); });
        var feil = [];
        var eks = match && brukEksisterende ? match.kunde.id : null;
        if (!eks) {
          if (!kv.navn) { f.navn.settFeil("Skriv klientens navn."); feil.push(f.navn); }
          if (kv.orgnr && !Brreg.gyldigOrgnr(kv.orgnr)) { f.orgnr.settFeil("Org.nr. er ikke gyldig."); feil.push(f.orgnr); }
          if (!(parseInt(kv.kundenr, 10) > 0)) { f.kundenr.settFeil("Skriv et kundenr."); feil.push(f.kundenr); }
          else if (Store.kundenrFinnes(kv.kundenr)) { f.kundenr.settFeil("Kundenr. er i bruk. Neste ledige er " + Store.nesteKundenr() + "."); feil.push(f.kundenr); }
        }
        if (!/^\d+\/\d{4}$/.test(sv.saksnr.replace(/\s/g, ""))) { sf.saksnr.settFeil("Skriv saksnr. som N/ÅÅÅÅ."); feil.push(sf.saksnr); }
        else if (Store.saksnrFinnes(sv.saksnr)) { sf.saksnr.settFeil("Saksnr. finnes allerede. Neste ledige er " + Store.nesteSaksnr() + "."); feil.push(sf.saksnr); }
        if (!sv.navn) { sf.navn.settFeil("Skriv sakens navn."); feil.push(sf.navn); }
        var pris = tolkBelop(sv.timepris);
        if (!isFinite(pris)) { sf.timepris.settFeil("Skriv timepris, f.eks. 2 690."); feil.push(sf.timepris); }
        if (feil.length) { feil[0].input.focus(); return; }
        if (prisUvanlig(pris)) {
          var fortsett = await bekreft({ tittel: "Uvanlig timepris", tekst: "Timeprisen er " + krHel(pris) + ". " + prisVarselTekst() + " Er det riktig?", ok: "Ja, lagre", avbryt: "Rett timeprisen" });
          if (!fortsett) { sf.timepris.input.focus(); sf.timepris.input.select(); return; }
        }
        sv.timepris = pris;
        sv.kilde = "oppdragsbekreftelse";
        lagreKnapp.disabled = true;
        try {
          var r = await Store.opprettKundeOgSak(kv, sv, eks);
          oppdragTekst = "";
          tekstF.input.value = "";
          erstatt(skjemaOmr, el("div", { class: "melding ok kvittering", role: "status" },
            el("p", { class: "melding-tittel" }, eks ? "Saken er opprettet hos eksisterende kunde." : "Kunden og saken er opprettet."),
            el("p", null, el("strong", null, r.sak.saksnr + " " + r.sak.navn), " · " + r.kunde.navn + " (kundenr. " + r.kunde.kundenr + ") · " + krHel(r.sak.timepris) + "/t"),
            el("div", { class: "knapperad" },
              el("button", { type: "button", class: "knapp", onclick: function () { hurtigforing({ sakId: r.sak.id }); } }, "Før timer på saken"),
              el("button", { type: "button", class: "knapp tekst", onclick: function () { gaaTil("saker"); } }, "Se saker og kunder"))));
          toast("Sak " + r.sak.saksnr + " er opprettet.", "ok");
        } catch (err) {
          toast(feilTekst(err), "feil");
        } finally { lagreKnapp.disabled = false; }
      });

      erstatt(skjemaOmr, form);
      tegnKundevalg();
      // Automatisk oppslag i Brreg
      if ((k.orgnr || k.navn) && !(match && brukEksisterende && match.kunde.orgnr)) bb.slaaOpp(true);
      var forsteTomme = [f.navn, sf.navn, sf.timepris].find(function (x) { return !x.input.value.trim(); });
      form.scrollIntoView({ behavior: "smooth", block: "start" });
      (forsteTomme || sf.navn).input.focus({ preventScroll: true });
    }

    node.appendChild(el("section", { class: "panel oppdrag-inn" },
      el("div", { class: "panel-hode" }, el("h2", null, "Hent opplysninger fra oppdragsbekreftelsen")),
      el("p", { class: "ingress-liten" }, "Feltene tolkes automatisk og kan rettes før kunden og saken opprettes. Org.nr. og firmanavn slås opp i Brønnøysundregistrene."),
      el("div", { class: "oppdrag-inndata" },
        el("div", { class: "oppdrag-tekst" }, tekstF, el("div", { class: "knapperad" }, tolkKnapp)),
        el("div", { class: "oppdrag-fil" }, filInput, slipp))));
    node.appendChild(skjemaOmr);
    return { node: node, oppdater: function () { /* skjemaet holdes urørt mens det redigeres */ } };
  }

  // =====================================================================
  // Seksjon: Rapport (tallene regnes i js/rapport.js – samme beløp som Excel-grunnlaget)
  // =====================================================================
  var rapportValg = { periode: "hittilIAar", fra: "", til: "", grupper: "kunde", status: "alle", sti: [] };   // huskes mens appen er åpen
  var RAPPORT_PERIODER = [["maaned", "Denne måneden"], ["forrigeMaaned", "Forrige måned"], ["kvartal", "Dette kvartalet"], ["hittilIAar", "Hittil i år"], ["iFjor", "I fjor"]];
  var MND_LANG = ["Januar", "Februar", "Mars", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Desember"];
  function prosent(x) { return x == null ? "–" : Math.round(x * 100) + " %"; }

  function visRapport() {
    var node = el("div", { class: "seksjon rapporter" });
    var v = rapportValg;
    var sisteRapport = null;
    var GRUPPER = [["kunde", "Klient"], ["sak", "Sak"], ["maaned", "Måned"]];

    function maanedNavn(nokkel) { return MND_LANG[+nokkel.slice(5, 7) - 1] + " " + nokkel.slice(0, 4); }
    function endringTekst(naa, forrige) {
      var e = window.Rapport.endring(naa, forrige);
      if (e == null) return forrige === 0 && naa ? "ingenting samme periode i fjor" : "";
      var p = Math.round(e * 100);
      return p === 0 ? "som samme periode i fjor" : p > 0 ? "opp " + p + " % fra i fjor" : "ned " + (-p) + " % fra i fjor";
    }
    function segment(navn, valg, aktivt, vedEndring) {
      var id = uid("seg");
      var sg = el("div", { class: "segment liten", role: "radiogroup", "aria-label": navn },
        valg.map(function (x) {
          return [el("input", { type: "radio", name: id, id: id + x[0], value: x[0], checked: x[0] === aktivt }), el("label", { for: id + x[0] }, x[1])];
        }));
      sg.addEventListener("change", function (e) { vedEndring(e.target.value); });
      return sg;
    }
    function periode() {
      if (v.periode === "egen") {
        if (!v.fra || !v.til) { var p = window.Rapport.periode("maaned", Store.idag()); v.fra = v.fra || p.fra; v.til = v.til || p.til; }
        return { fra: v.fra, til: v.til };
      }
      return window.Rapport.periode(v.periode, Store.idag());
    }
    function filter() {
      var f = { status: v.status };
      v.sti.forEach(function (x) { if (x.type === "kunde") f.kundeId = x.id; if (x.type === "sak") f.sakId = x.id; });
      return f;
    }
    function grupper() {
      var sist = v.sti[v.sti.length - 1];
      if (sist && sist.type === "kunde") return "sak";
      if (sist && sist.type === "sak") return "linjer";
      return v.grupper;
    }
    function lag(ekstra) {
      var p = periode(), gr = grupper();
      return window.Rapport.lag(Store.data(), Store.innst(), Object.assign({ fra: p.fra, til: p.til, grupper: gr === "linjer" ? "sak" : gr, filter: filter(), sammenlign: true }, ekstra || {}));
    }

    function oppdater(fokus) {
      var r;
      try { r = lag(); } catch (e) {
        erstatt(node, filterLinje(), el("p", { class: "felt-feil", role: "alert" }, feilTekst(e)));
        return;
      }
      sisteRapport = r;
      var gr = grupper();
      var a = r.sum, b = r.sumForrige;
      var periodeTekst = dato(r.periode.fra) + " – " + dato(r.periode.til);

      var nokkel = el("div", { class: "nokkeltall rapport-nokkel", role: "status", "aria-live": "polite" },
        nokkeltall("Timer", t(a.timer), a.timer ? "herav " + t(a.fakturerbareTimer) + " fakturerbart (" + prosent(a.faktAndel) + ")" : "ingen timer i perioden"),
        nokkeltall("Salær", krHel(a.honorar), (b ? endringTekst(a.honorar, b.honorar) : "") || "eks. mva"),
        nokkeltall("Ufakturert", krHel(a.ufakturert), "fakturert " + krHel(a.fakturert)),
        nokkeltall("Utlegg og kjøring", krHel(a.utlegg), a.km ? "herav " + String(a.km).replace(".", ",") + " km" : "eks. mva"));

      var innhold;
      if (!r.linjer.length) {
        innhold = panel("Resultat", tomTilstand(v.sti.length || v.status !== "alle" ? "Ingen føringer med disse valgene." : "Ingen føringer i perioden.",
          v.periode !== "hittilIAar" ? "Vis hittil i år" : null, function () { v.periode = "hittilIAar"; v.sti = []; v.status = "alle"; oppdater(); }));
      } else if (gr === "linjer") {
        innhold = linjePanel(r);
      } else {
        innhold = el("div", { class: "rapport-kol" }, trendPanel(r, gr), stolpePanel(r, gr), tabellPanel(r, gr, periodeTekst));
      }
      erstatt(node,
        filterLinje(),
        sti(),
        el("p", { class: "rapport-periode" }, periodeTekst + (r.forrige ? " · sammenlignet med " + dato(r.forrige.fra) + " – " + dato(r.forrige.til) : "")),
        nokkel,
        innhold,
        el("div", { class: "rapport-eksport" },
          el("button", { type: "button", class: "knapp sekundaer", onclick: lastNedExcel, disabled: !r.linjer.length }, ikon("last"), "Last ned Excel"),
          el("button", { type: "button", class: "knapp tekst rapport-skriv", onclick: function () { window.print(); } }, "Skriv ut")));
      if (fokus) { var f = node.querySelector(fokus); if (f) f.focus(); }
    }

    function filterLinje() {
      var p = periode();
      // Fra/til er alltid synlige og viser valgt periode. Endres en dato, blir det en egen periode (ingen knapp valgt).
      function sett(felt) { return function (x) { v.fra = p.fra; v.til = p.til; v[felt] = x; v.periode = "egen"; }; }
      return el("div", { class: "rapport-filter" },
        el("div", { class: "rapport-valg" }, el("span", { class: "rapport-etikett" }, "Periode"),
          segment("Periode", RAPPORT_PERIODER, v.periode, function (x) { v.periode = x; oppdater(".rapport-filter .segment input:checked"); })),
        el("div", { class: "rapport-datoer" }, datoFelt("Fra", p.fra, sett("fra")), datoFelt("Til", p.til, sett("til"))),
        v.sti.length ? null : el("div", { class: "rapport-valg" }, el("span", { class: "rapport-etikett" }, "Grupper etter"),
          segment("Grupper etter", GRUPPER, grupper(), function (x) { v.grupper = x; oppdater(); })),
        el("div", { class: "rapport-valg" }, el("span", { class: "rapport-etikett" }, "Status"),
          segment("Status", [["alle", "Alle"], ["ufakturert", "Ufakturert"], ["fakturert", "Fakturert"]], v.status, function (x) { v.status = x; oppdater(); })));
    }
    function datoFelt(navn, verdi, sett) {
      var id = uid("rdato");
      var inp = el("input", { type: "date", id: id, value: verdi, onchange: function () { if (inp.value) { sett(inp.value); oppdater("#" + id); } } });
      return el("div", { class: "felt" }, el("label", { for: id }, navn), inp);
    }

    function sti() {
      if (!v.sti.length) return null;
      var ledd = [el("button", { type: "button", class: "rapport-lenke", onclick: function () { v.sti = []; oppdater(".rapport-sti button"); } }, "Alle")];
      v.sti.forEach(function (x, i) {
        ledd.push(el("span", { "aria-hidden": "true" }, " › "));
        ledd.push(i === v.sti.length - 1 ? el("strong", { "aria-current": "location" }, x.navn)
          : el("button", { type: "button", class: "rapport-lenke", onclick: function () { v.sti = v.sti.slice(0, i + 1); oppdater(".rapport-sti strong"); } }, x.navn));
      });
      return el("nav", { class: "rapport-sti", "aria-label": "Hvor du er i rapporten" }, ledd);
    }

    function kanKlikke(gr) { return gr === "kunde" || gr === "sak"; }
    function klikk(gr, x) {
      if (gr === "kunde" && x.kundeId) v.sti.push({ type: "kunde", id: x.kundeId, navn: x.navn });
      else if (gr === "sak" && x.sakId) v.sti.push({ type: "sak", id: x.sakId, navn: x.navn });
      else return;
      oppdater(".rapport-sti strong");
    }
    function radNavn(gr, x) { return gr === "maaned" ? maanedNavn(x.nokkel) : x.navn; }

    /** Søyler per måned: salær i perioden (mørk) ved siden av samme måned i fjor (lys). Vises når perioden dekker flere måneder. */
    function trendPanel(r, gr) {
      var fra = r.periode.fra.slice(0, 7), til = r.periode.til.slice(0, 7);
      if (fra === til) return null;
      var naa = gr === "maaned" ? r : lag({ grupper: "maaned", sammenlign: false });
      var ifjor = r.forrige ? lag({ fra: r.forrige.fra, til: r.forrige.til, grupper: "maaned", sammenlign: false }) : { rader: [] };
      function kart(x) { var m = {}; x.rader.forEach(function (y) { m[y.nokkel] = y.honorar; }); return m; }
      var a = kart(naa), b = kart(ifjor), mnd = [];
      for (var y = +fra.slice(0, 4), m = +fra.slice(5, 7); y + "-" + pad(m) <= til && mnd.length < 36; m === 12 ? (y++, m = 1) : m++) {
        var k = y + "-" + pad(m);
        mnd.push({ nokkel: k, naa: a[k] || 0, ifjor: b[(y - 1) + "-" + pad(m)] || 0 });
      }
      var maks = mnd.reduce(function (sum, x) { return Math.max(sum, x.naa, x.ifjor); }, 0);
      if (!maks) return null;
      var harIfjor = mnd.some(function (x) { return x.ifjor > 0; });
      return panel("Salær per måned", el("div", { class: "trend-boks" },
        el("p", { class: "trend-maks", "aria-hidden": "true" }, krHel(maks)),
        el("ol", { class: "trend", "aria-label": "Salær per måned" }, mnd.map(function (x) {
          return el("li", { class: "trend-kol", title: maanedNavn(x.nokkel) + ": " + krHel(x.naa) + (harIfjor ? " · i fjor " + krHel(x.ifjor) : "") },
            el("span", { class: "trend-soyler", "aria-hidden": "true" },
              harIfjor ? el("span", { class: "trend-s trend-ifjor", style: "height:" + (x.ifjor / maks * 100).toFixed(1) + "%" }) : null,
              el("span", { class: "trend-s trend-naa", style: "height:" + (x.naa / maks * 100).toFixed(1) + "%" })),
            el("span", { class: "trend-navn" }, MND_LANG[+x.nokkel.slice(5, 7) - 1].slice(0, 3).toLowerCase()),
            el("span", { class: "skjult-fil" }, krHel(x.naa)));
        })),
        harIfjor ? el("p", { class: "dag-forklaring" }, el("span", { class: "fork trend-naa" }), "perioden ", el("span", { class: "fork trend-ifjor fork-ifjor" }), "samme måned i fjor") : null));
    }

    function stolpePanel(r, gr) {
      var rader = gr === "maaned" ? r.rader : r.rader.slice(0, 8);
      var maal = r.sum.honorar ? "honorar" : "timer";
      var maks = rader.reduce(function (m, x) { return Math.max(m, x[maal]); }, 0) || 1;
      var tittel = gr === "maaned" ? "Per måned" : r.rader.length > 8 ? "Største 8" : "Fordeling";
      return panel(tittel, el("ul", { class: "stolper", "aria-hidden": "true" }, rader.map(function (x) {
        return el("li", { class: "stolpe" },
          el("div", { class: "stolpe-tekst" }, el("span", { class: "stolpe-navn" }, radNavn(gr, x)), x.under ? el("small", null, x.under) : null),
          el("div", { class: "stolpe-spor" }, el("div", { class: "stolpe-fyll", style: "width:" + (x[maal] / maks * 100).toFixed(1) + "%" })),
          el("div", { class: "stolpe-tall" }, el("strong", null, maal === "honorar" ? krHel(x.honorar) : t(x.timer)), el("small", null, maal === "honorar" ? t(x.timer) : "")));
      })));
    }

    function tabellPanel(r, gr, periodeTekst) {
      var navnKol = { kunde: "Klient", sak: "Sak", maaned: "Måned" }[gr];
      var kol = [["Timer", function (x) { return t(x.timer); }], ["Fakturerbart", function (x) { return t(x.fakturerbareTimer); }],
        ["Salær", function (x) { return kr(x.honorar); }], ["Utlegg", function (x) { return x.utlegg ? kr(x.utlegg) : "–"; }],
        ["Ufakturert", function (x) { return x.ufakturert ? kr(x.ufakturert) : "–"; }],
        ["Eff. timepris", function (x) { return x.effektivTimepris == null ? "–" : krHel(x.effektivTimepris); }]];
      return panel("Tabell", el("div", { class: "tabell-boks" }, el("table", { class: "tabell rapport-tabell" },
        el("caption", { class: "skjult-fil" }, navnKol + ", " + periodeTekst),
        el("thead", null, el("tr", null, el("th", { scope: "col" }, navnKol), kol.map(function (k) { return el("th", { scope: "col", class: "tall" }, k[0]); }))),
        el("tbody", null, r.rader.map(function (x) {
          var navn = radNavn(gr, x);
          return el("tr", null,
            el("th", { scope: "row", "data-etikett": navnKol }, kanKlikke(gr)
              ? el("button", { type: "button", class: "rapport-lenke rapport-ned", onclick: function () { klikk(gr, x); } }, navn) : navn,
              x.under ? el("small", { class: "rapport-under" }, x.under) : null),
            kol.map(function (k) { return el("td", { class: "tall", "data-etikett": k[0] }, k[1](x)); }));
        })),
        el("tfoot", null, el("tr", null, el("th", { scope: "row" }, "Sum"),
          kol.map(function (k) { return el("td", { class: "tall", "data-etikett": k[0] }, k[1](r.sum)); }))))),
        { handling: el("p", { class: "felt-hint rapport-forklaring" }, "Eff. timepris = salær delt på alle timer.") });
    }

    function linjePanel(r) {
      var TYPE = { time: "Timer", utlegg: "Utlegg", km: "Kjøring" };
      return panel("Føringer", el("div", { class: "tabell-boks" }, el("table", { class: "tabell rapport-tabell" },
        el("caption", { class: "skjult-fil" }, "Føringer"),
        el("thead", null, el("tr", null, ["Dato", "Beskrivelse", "Timer", "Beløp", "Status"].map(function (h, i) { return el("th", { scope: "col", class: i >= 2 && i <= 3 ? "tall" : null }, h); }))),
        el("tbody", null, r.linjer.slice().sort(function (a, b) { return a.linje.dato < b.linje.dato ? 1 : -1; }).map(function (x) {
          var l = x.linje, tid = x.type === "time";
          return el("tr", null,
            el("td", { "data-etikett": "Dato" }, dato(l.dato)),
            el("td", { "data-etikett": "Beskrivelse" }, l.beskrivelse || TYPE[x.type]),
            el("td", { class: "tall", "data-etikett": "Timer" }, tid ? t(l.timer) : TYPE[x.type]),
            el("td", { class: "tall", "data-etikett": "Beløp" }, kr(x.belop)),
            el("td", { "data-etikett": "Status" }, x.fakturert ? "Fakturert" : tid && l.fakturerbar === false ? "Ikke fakturerbar" : "Ufakturert"));
        })),
        el("tfoot", null, el("tr", null, el("th", { scope: "row", colspan: "2" }, "Sum"),
          el("td", { class: "tall", "data-etikett": "Timer" }, t(r.sum.timer)), el("td", { class: "tall", "data-etikett": "Beløp" }, kr(r.sum.grunnlag)), el("td", null, ""))))));
    }

    async function lastNedExcel() {
      var r = sisteRapport;
      if (!r) return;
      try {
        var gr = grupper();
        var buf = await window.Faktura.lagRapportXlsx(r, Store.innst(), {
          gruppeNavn: { kunde: "Klient", sak: "Sak", linjer: "Sak", maaned: "Måned" }[gr],
          radNavn: function (x) { return radNavn(gr, x); },
          sak: Store.sak, kunde: Store.kunde,
          periodeTekst: dato(r.periode.fra) + " – " + dato(r.periode.til),
          filterTekst: v.sti.map(function (x) { return x.navn; }).join(" › ") + (v.status !== "alle" ? (v.sti.length ? " · " : "") + (v.status === "fakturert" ? "Fakturert" : "Ufakturert") : "")
        });
        lastNed(buf, "Rapport " + r.periode.fra + " til " + r.periode.til + ".xlsx");
      } catch (e) { toast("Kunne ikke lage Excel-fila: " + feilTekst(e), "feil"); }
    }

    oppdater();
    return { node: node, oppdater: function () { oppdater(); } };
  }

  // =====================================================================
  // Seksjon: Fakturering
  // =====================================================================
  function lastNed(buffer, navn) {
    var blob = new Blob([buffer], { type: Store.XLSX_TYPE });
    var url = URL.createObjectURL(blob);
    var a = el("a", { href: url, download: navn, class: "skjult-fil" });
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  function grunnlagTabell(g) {
    var hode = ["Klient", "Sak", "Timer", "Timepris", "Salær", "Utlegg", "Grunnlag", "MVA", "Totalt"];
    return el("div", { class: "tabell-boks" }, el("table", { class: "tabell" },
      el("thead", null, el("tr", null, hode.map(function (h, i) { return el("th", { scope: "col", class: i >= 2 ? "tall" : null }, h); }))),
      el("tbody", null, g.perSak.map(function (r) {
        return el("tr", null,
          el("td", { "data-etikett": "Klient" }, r.kunde ? r.kunde.navn : ""),
          el("td", { "data-etikett": "Sak" }, el("span", { class: "td-nr" }, r.sak ? r.sak.saksnr : ""), " ", r.sak ? r.sak.navn : ""),
          el("td", { class: "tall", "data-etikett": "Timer" }, tTall(r.timer)),
          el("td", { class: "tall", "data-etikett": "Timepris" }, krHel(r.timepris) + (r.blandetSats ? " (snitt)" : "")),
          el("td", { class: "tall", "data-etikett": "Salær" }, kr(r.salaer)),
          el("td", { class: "tall", "data-etikett": "Utlegg" }, r.utlegg ? kr(r.utlegg) : "–"),
          el("td", { class: "tall", "data-etikett": "Grunnlag" }, kr(r.grunnlag)),
          el("td", { class: "tall", "data-etikett": "MVA" }, kr(r.mva)),
          el("td", { class: "tall sterk", "data-etikett": "Totalt" }, kr(r.total)));
      })),
      el("tfoot", null, el("tr", null,
        el("th", { scope: "row", colspan: "2" }, "Sum"),
        el("td", { class: "tall", "data-etikett": "Timer" }, tTall(g.sum.timer)),
        el("td", { class: "tall tom-celle" }, ""),
        el("td", { class: "tall", "data-etikett": "Salær" }, kr(g.sum.salaer)),
        el("td", { class: "tall", "data-etikett": "Utlegg" }, g.sum.utlegg ? kr(g.sum.utlegg) : "–"),
        el("td", { class: "tall", "data-etikett": "Grunnlag" }, kr(g.sum.grunnlag)),
        el("td", { class: "tall", "data-etikett": "MVA" }, kr(g.sum.mva)),
        el("td", { class: "tall sterk", "data-etikett": "Totalt" }, kr(g.sum.total))))));
  }

  function visFaktura() {
    var node = el("div", { class: "seksjon faktura" });
    var arbeider = false;

    async function lastNedLopende() {
      try {
        var buf = await Store.lagXlsx();
        lastNed(buf, "Faktureringsgrunnlag " + Store.idag() + ".xlsx");
      } catch (e) { toast("Kunne ikke lage Excel-fila: " + feilTekst(e), "feil"); }
    }

    async function sendNaa(g) {
      var i = Store.innst();
      if (!i.mottakerEpost) { toast("Legg inn e-postadressen til View under Innstillinger først.", "feil"); gaaTil("innst"); return; }
      var ok = await bekreft({
        tittel: "Sende faktureringsgrunnlaget nå?",
        ok: "Send nå",
        tekst: el("div", { class: "send-oppsummering" },
          el("dl", { class: "dl" },
            el("dt", null, "Til"), el("dd", null, i.mottakerNavn + " <" + i.mottakerEpost + ">"),
            i.kopiEpost ? [el("dt", null, "Kopi"), el("dd", null, i.kopiEpost)] : null,
            el("dt", null, "Emne"), el("dd", null, i.emne),
            el("dt", null, "Vedlegg"), el("dd", null, "Faktureringsgrunnlag " + Store.idag() + ".xlsx"),
            el("dt", null, "Innhold"), el("dd", null, g.antallLinjer + " linjer · " + g.perSak.length + " saker · " + kr(g.sum.total) + " inkl. mva")),
          el("p", null, "Linjene låses etter sending. Den faste automatiske sendingen " + sendeTidTekst(Store.nesteSending()) + " går som før, med linjer som føres etter dette."),
          erDemo() ? el("p", { class: "melding advarsel" }, "Demo: ingen e-post sendes, sendingen simuleres.") : null)
      });
      if (!ok) return;
      arbeider = true; oppdater();
      try {
        var r = await Store.sendNaa();
        toast((erDemo() ? "Demo: sending simulert. " : "Sendt til " + i.mottakerEpost + ". ") + "Arkivert som «" + r.navn + "».", "ok");
      } catch (e) {
        toast("Sendingen feilet: " + feilTekst(e), "feil");
      } finally { arbeider = false; oppdater(); }
    }

    async function lastNedBatch(b) {
      try {
        var buf = await Store.lagXlsx(Store.linjerForBatch(b.id));
        var navn = (b.fil || "").split("/").pop() || ("Faktureringsgrunnlag " + b.sendt.slice(0, 10) + ".xlsx");
        lastNed(buf, navn);
      } catch (e) { toast("Kunne ikke lage Excel-fila: " + feilTekst(e), "feil"); }
    }

    function oppdater() {
      var i = Store.innst();
      var g = null, gFeil = null;
      try { g = Store.grunnlag(); } catch (e) { gFeil = e; }
      var fs = Store.filStatus();
      var harLinjer = g && g.antallLinjer > 0;

      var filTekst = erDemo()
        ? (fs.finnes ? "Løpende fil (simulert i demo) oppdatert " + (fs.oppdatert ? dato(fs.oppdatert) + " kl. " + klokkeslett(fs.oppdatert) : "") : "Ingen løpende fil – ingenting å sende.")
        : (fs.arbeider ? "Oppdaterer fila i OneDrive …" : fs.feil ? "Fila i OneDrive ble ikke oppdatert: " + fs.feil :
          fs.finnes ? "Timeføring/Til regnskap/Faktureringsgrunnlag.xlsx · oppdatert " + (fs.oppdatert ? dato(fs.oppdatert) + " kl. " + klokkeslett(fs.oppdatert) : "") : "Ingen løpende fil i OneDrive – ingenting å sende.");

      var sendKnapp = el("button", { type: "button", class: "knapp", disabled: !harLinjer || arbeider || !i.mottakerEpost, onclick: function () { sendNaa(g); } }, ikon("send"), arbeider ? "Sender …" : "Send nå");
      var lastKnapp = el("button", { type: "button", class: "knapp sekundaer", disabled: !harLinjer, onclick: lastNedLopende }, ikon("last"), "Last ned Excel");

      var topp = el("section", { class: "faktura-topp" },
        el("div", { class: "faktura-sum" },
          etikett("Løpende grunnlag"),
          el("p", { class: "faktura-tall" }, g ? kr(g.sum.total) : "–"),
          el("p", { class: "faktura-under" }, g ? "inkl. " + kr(g.sum.mva) + " mva (" + tTall(g.mvaSats != null ? g.mvaSats : i.mvaSats) + " %) · " + kr(g.sum.grunnlag) + " eks. mva" : ""),
          g && harLinjer ? el("p", { class: "faktura-periode" }, g.antallLinjer + " linjer · " + t(g.sum.timer) + " fakturerbart · periode " + dato(g.periode.fra) + "–" + dato(g.periode.til)) : null),
        el("div", { class: "faktura-handling" },
          el("div", { class: "knapperad" }, lastKnapp, sendKnapp),
          i.mottakerEpost ? el("p", { class: "faktura-mottaker" }, "Sendes til " + i.mottakerNavn + " <" + i.mottakerEpost + ">" + (i.kopiEpost ? ", kopi " + i.kopiEpost : ""))
            : el("button", { type: "button", class: "chip chip-advarsel chip-knapp", onclick: function () { gaaTil("innst"); } }, ikon("advarsel"), "Mangler e-post til View – legg inn under Innstillinger"),
          el("p", { class: "faktura-fil" }, filTekst),
          i.sendingAktiv ? el("p", { class: "faktura-auto" }, "Neste automatiske sending: " + sendeTidTekst(Store.nesteSending()) + " (" + nedtelling(Store.nesteSending()) + ")") : el("p", { class: "faktura-auto" }, "Automatisk sending er slått av.")));

      var tabell = gFeil ? el("p", { class: "melding feil" }, "Kunne ikke beregne grunnlaget: " + feilTekst(gFeil))
        : (harLinjer ? (g.perSak.length ? grunnlagTabell(g) : tomTilstand("Kun ikke-fakturerbare timer siden forrige sending.")) : tomTilstand("Ingen ufakturerte linjer. Nye føringer havner her automatisk.", "Før timer", function () { hurtigforing(); }));

      var batcher = Store.sendteBatcher();
      var historikk = batcher.length ? el("ul", { class: "historikk" }, batcher.map(function (b) {
        var lb = Store.linjerForBatch(b.id);
        var gb = null;
        try { gb = Store.grunnlag(lb); } catch (e) { /* */ }
        return el("li", { class: "hist" },
          el("div", { class: "hist-dato" }, chip("Sendt " + dato(b.sendt), "sendt"), el("small", null, "kl. " + klokkeslett(b.sendt))),
          el("div", { class: "hist-info" }, el("strong", null, (b.fil || "").split("/").pop() || "Faktureringsgrunnlag"),
            el("small", null, (lb.timer.length + lb.utlegg.length) + " linjer" + (gb && gb.periode.fra ? " · " + dato(gb.periode.fra) + "–" + dato(gb.periode.til) : ""))),
          el("div", { class: "hist-sum" }, gb ? kr(gb.sum.total) : ""),
          el("button", { type: "button", class: "knapp tekst liten", onclick: function () { lastNedBatch(b); }, "aria-label": "Last ned grunnlaget sendt " + dato(b.sendt) }, ikon("last", "ikon-liten"), "Last ned"));
      })) : tomTilstand("Ingen grunnlag er sendt ennå.");

      erstatt(node, topp,
        panel("Per sak", tabell, { klasse: "panel-tabell" }),
        panel("Sendt til regnskap", historikk));
    }
    oppdater();
    return { node: node, oppdater: function () { if (!arbeider) oppdater(); } };
  }

  // =====================================================================
  // Seksjon: Innstillinger
  // =====================================================================
  function visInnst() {
    var node = el("div", { class: "seksjon innst" });
    var i = Store.innst();
    var f = {
      mottakerNavn: felt({ etikett: "Mottaker hos View", verdi: i.mottakerNavn, autocomplete: "off" }),
      mottakerEpost: felt({ etikett: "Mottakerens e-post", type: "email", verdi: i.mottakerEpost, placeholder: "navn@view.no", hint: "Faktureringsgrunnlaget sendes hit. Uten adresse sendes ingenting." }),
      kopiEpost: felt({ etikett: "Kopi til", type: "text", verdi: i.kopiEpost, placeholder: "Valgfritt – flere adresser skilles med komma", inputmode: "email" }),
      emne: felt({ etikett: "Emne", verdi: i.emne }),
      melding: felt({ etikett: "Melding", type: "textarea", rader: 6, verdi: i.melding }),
      rytme: felt({ etikett: "Sendes til View", type: "select", verdi: i.rytme, valg: [{ verdi: "annenhver", tekst: "Annenhver mandag kl. 07:00" }, { verdi: "maaned", tekst: "Hvert månedsskifte – den 1. kl. 07:00" }] }),
      betalingsfristDager: felt({ etikett: "Betalingsfrist (dager)", type: "number", verdi: i.betalingsfristDager, min: "0", max: "365", step: "1", inputmode: "numeric", hint: "Brukes i grunnlaget når saken ikke har egne betalingsbetingelser fra oppdragsbekreftelsen." }),
      mvaSats: felt({ etikett: "MVA-sats (%)", type: "number", verdi: i.mvaSats, min: "0", max: "100", step: "0.1", inputmode: "decimal" })
    };
    var nesteTekst = el("strong", null, sendeTidTekst(Store.nesteSending()));
    var omTekst = el("p", null, "Timer føres her, samles i en løpende fil i OneDrive og sendes automatisk til View " + rytmeTekst(i) + ".");
    var aktivF = bryter({ etikett: "Automatisk sending er på", verdi: i.sendingAktiv });
    aktivF.input.addEventListener("change", function () { aktivF.querySelector("label span:last-child").textContent = aktivF.input.checked ? "Automatisk sending er på" : "Automatisk sending er av"; });
    if (!i.sendingAktiv) aktivF.querySelector("label span:last-child").textContent = "Automatisk sending er av";
    var mangler = el("div", { class: "melding advarsel", role: "status", hidden: !!i.mottakerEpost },
      el("p", { class: "melding-tittel" }, ikon("advarsel", "ikon-liten"), "Mangler e-post til View"),
      el("p", null, "Legg inn e-postadressen til " + (i.mottakerNavn || "mottakeren") + " for at faktureringsgrunnlaget skal kunne sendes."));
    var lagre = el("button", { type: "submit", class: "knapp" }, "Lagre innstillinger");
    var form = el("form", { class: "skjema", novalidate: true },
      mangler,
      el("fieldset", { class: "gruppe" }, el("legend", null, "Mottaker"),
        el("div", { class: "grid-2" }, f.mottakerNavn, f.mottakerEpost), f.kopiEpost),
      el("fieldset", { class: "gruppe" }, el("legend", null, "E-posten"), f.emne, f.melding),
      el("fieldset", { class: "gruppe" }, el("legend", null, "Sending og avgift"),
        aktivF,
        el("div", { class: "rytme" },
          el("p", { class: "rytme-neste" }, el("span", null, "Neste automatiske sending"), nesteTekst),
          el("div", { class: "grid-2" }, f.rytme, f.betalingsfristDager),
          el("p", { class: "felt-hint" }, "Flyten i Microsoft 365 sjekker hver morgen kl. 07:00 og sender bare på dagene som passer valget her.")),
        el("div", { class: "grid-3" }, f.mvaSats),
        el("p", { class: "felt-hint" }, erDemo() ? "I demo lagres innstillingene bare i denne nettleseren." : "Lagres i OneDrive (Timeføring/innstillinger.json). Power Automate-flyten leser den samme fila.")),
      el("div", { class: "knapperad" }, lagre));

    form.addEventListener("submit", async function (e) {
      e.preventDefault();
      Object.keys(f).forEach(function (n) { f[n].settFeil(""); });
      var v = {
        mottakerNavn: f.mottakerNavn.input.value.trim(),
        mottakerEpost: f.mottakerEpost.input.value.trim(),
        kopiEpost: f.kopiEpost.input.value.trim(),
        emne: f.emne.input.value.trim(),
        melding: f.melding.input.value,
        mvaSats: Number(String(f.mvaSats.input.value).replace(",", ".")),
        rytme: f.rytme.input.value === "maaned" ? "maaned" : "annenhver",
        betalingsfristDager: parseInt(f.betalingsfristDager.input.value, 10),
        sendingAktiv: aktivF.input.checked
      };
      if (v.rytme === "maaned" && Store.innst().rytme !== "maaned") v.rytmeFra = Store.idag();
      var feil = [];
      if (v.mottakerEpost && !Store.gyldigEpost(v.mottakerEpost)) { f.mottakerEpost.settFeil("Skriv en gyldig e-postadresse, f.eks. navn@view.no."); feil.push(f.mottakerEpost); }
      if (v.kopiEpost && !v.kopiEpost.split(/[;,\s]+/).filter(Boolean).every(Store.gyldigEpost)) { f.kopiEpost.settFeil("En av adressene er ikke gyldig."); feil.push(f.kopiEpost); }
      if (!v.emne) { f.emne.settFeil("Skriv et emne."); feil.push(f.emne); }
      if (!(v.mvaSats >= 0 && v.mvaSats <= 100)) { f.mvaSats.settFeil("Mellom 0 og 100."); feil.push(f.mvaSats); }
      if (!(v.betalingsfristDager >= 0 && v.betalingsfristDager <= 365)) { f.betalingsfristDager.settFeil("Mellom 0 og 365 dager."); feil.push(f.betalingsfristDager); }
      if (feil.length) { feil[0].input.focus(); return; }
      lagre.disabled = true;
      try {
        await Store.lagreInnstillinger(v);
        mangler.hidden = !!v.mottakerEpost;
        nesteTekst.textContent = sendeTidTekst(Store.nesteSending());
        omTekst.textContent = "Timer føres her, samles i en løpende fil i OneDrive og sendes automatisk til View " + rytmeTekst(Store.innst()) + ".";
        toast("Innstillingene er lagret.", "ok");
      } catch (err) { toast(feilTekst(err), "feil"); }
      finally { lagre.disabled = false; }
    });

    var konto = erDemo() ? null : Auth.konto();
    var kontoPanel = panel(erDemo() ? "Demo" : "Konto og lagring", el("div", { class: "konto" },
      erDemo()
        ? [el("p", null, "Du ser eksempeldata. Ingenting her er ekte klienter, og ingenting sendes."),
          el("button", { type: "button", class: "knapp sekundaer", onclick: async function () {
            if (await bekreft({ tittel: "Tilbakestille demodata?", tekst: "Alle endringer du har gjort i demoen blir borte.", ok: "Tilbakestill", farlig: true })) {
              Store.nullstillDemo(); await Store.start("demo"); gaaTil("innst"); toast("Demodata er tilbakestilt.", "ok");
            }
          } }, "Tilbakestill demodata")]
        : [el("dl", { class: "dl" },
            el("dt", null, "Innlogget"), el("dd", null, konto ? konto.username : ""),
            el("dt", null, "Lagring"), el("dd", null, "OneDrive › Timeføring"),
            el("dt", null, "Utlogging"), el("dd", null, "Automatisk etter 30 minutter uten aktivitet")),
          el("button", { type: "button", class: "knapp sekundaer", onclick: async function () {
            try { await Store.lastPaaNytt(); toast("Data er lastet på nytt fra OneDrive.", "ok"); } catch (e) { toast(feilTekst(e), "feil"); }
          } }, "Last inn på nytt fra OneDrive")]));

    var hjelpPanel = panel("Om timeføringen", el("div", { class: "konto" },
      omTekst,
      el("button", { type: "button", class: "knapp sekundaer", onclick: visHjelp }, "Slik fungerer det"),
      el("p", { class: "firma" }, FIRMA.navn, el("br"), "Org.nr. " + FIRMA.orgnr)));
    node.appendChild(el("div", { class: "innst-grid" }, el("section", { class: "panel" }, form), el("div", { class: "innst-side" }, hjelpPanel, kontoPanel)));
    return { node: node, oppdater: function () { mangler.hidden = !!Store.innst().mottakerEpost; } };
  }

  function rytmeTekst(i) { return i && i.rytme === "maaned" ? "den 1. i hver måned" : "annenhver mandag"; }
  function stor(t) { return t.charAt(0).toUpperCase() + t.slice(1); }

  function visHjelp() {
    var i = Store.innst();
    var mottaker = i.mottakerNavn || "mottakeren";
    var steg = [
      ["Før timer og utlegg", "På PC eller mobil. Alt lagres i OneDrive under «Timeføring» – ikke i nettleseren. Kjøring føres i km og faktureres etter statens sats (med mva)."],
      ["Utlegg med kvittering", "Trykk «Nytt utlegg» (på forsiden, øverst til høyre eller tasten U). Velg «Skann kvittering»: appen finner kanten på kvitteringen og retter bildet opp. Treffer ikke rammen, drar du de fire hjørnene. Deretter leser appen beløp og dato og fyller inn feltene – kontroller dem før du lagrer. Alt skjer i nettleseren; bildet sendes ikke til noen tjeneste. Bildet følger med i Excel-fila til regnskap."],
      ["Rett opp feil under «Førte timer»", "Trykk på en linje for å endre den, eller «Flytt» for å legge den på riktig klient og sak. Det går bare før linjen er sendt til regnskap."],
      ["Løpende fil i OneDrive", "Timeføring › Til regnskap › Faktureringsgrunnlag.xlsx oppdateres automatisk med alle ufakturerte linjer."],
      ["Sendes automatisk til View", stor(rytmeTekst(i)) + " kl. 07:00 sender flyten i Microsoft 365 fila til " + mottaker + " hos View og flytter den til Timeføring › Sendt. Neste gang: " + sendeTidTekst(Store.nesteSending()) + "."],
      ["Linjene låses", "Linjene som var med i fila merkes «Sendt» og kan ikke endres. Nye føringer havner i neste periode."]
    ];
    aapneDialog({
      tittel: "Slik fungerer timeføringen", klasse: "smal",
      innhold: el("div", { class: "hjelp" },
        el("ol", { class: "hjelp-steg" }, steg.map(function (x) { return el("li", null, el("strong", null, x[0]), el("span", null, x[1])); })),
        el("p", { class: "felt-hint" }, "«Send nå» under Fakturering sender med en gang. Den faste rytmen endres ikke. Uten ufakturerte linjer finnes ingen fil, og ingenting sendes."),
        el("p", { class: "firma" }, FIRMA.navn + " · Org.nr. " + FIRMA.orgnr))
    });
  }

  // =====================================================================
  // Innlogging, oppstart og utlogging
  // =====================================================================
  function demoTillatt() { return !Auth.konfigurert() || location.hash === "#demo"; }

  function visLogin(melding) {
    rot.className = "login-side";
    var loginKnapp = el("button", { type: "button", class: "knapp messing stor", disabled: !Auth.konfigurert(), onclick: function () {
      loginKnapp.disabled = true;
      loginKnapp.textContent = "Sender deg til Microsoft …";
      Auth.login().catch(function (e) { loginKnapp.disabled = false; loginKnapp.textContent = "Logg inn med Microsoft"; vis(feilTekst(e)); });
    } }, el("span", { class: "ms-logo", "aria-hidden": "true" }, el("i"), el("i"), el("i"), el("i")), "Logg inn med Microsoft");
    var meldEl = el("p", { class: "login-melding", role: "status", hidden: !melding }, melding || "");
    function vis(t) { meldEl.textContent = t; meldEl.hidden = !t; }
    erstatt(rot, el("main", { class: "login" },
      el("div", { class: "login-kort" },
        el("img", { class: "login-logo", src: "/assets/logo-negativ.svg", alt: "Advokat Geir Frøholm AS", width: "500", height: "148" }),
        el("div", { class: "login-tekst" },
          el("h1", null, "Timeføring"),
          el("p", null, "Logg inn med Microsoft-kontoen din på advokatfroholm.no.")),
        meldEl,
        el("div", { class: "login-knapper" },
          loginKnapp,
          !Auth.konfigurert() ? el("p", { class: "login-hint" }, "Innlogging er ikke satt opp ennå.") : null,
          demoTillatt() ? el("button", { type: "button", class: "knapp lys", onclick: function () { startApp("demo"); } }, "Åpne demo") : null),
        demoTillatt() ? el("p", { class: "login-hint" }, "Demoen bruker eksempeldata og lagrer bare i denne nettleseren.") : null),
      el("p", { class: "login-fot" }, "Kun for " + FIRMA.navn + " · Org.nr. " + FIRMA.orgnr),
      el("p", { class: "opphav opphav-login" }, OPPHAV)));
    var f = rot.querySelector(".login .knapp:not([disabled])");
    if (f) f.focus();
  }

  var avlyttStore = null;
  var synkSist = 0;
  function vedSynlig() {
    if (document.visibilityState !== "visible" || !Store.modus()) return;
    if (Date.now() - synkSist < 60000) return;
    synkSist = Date.now();
    Store.synk().catch(function (e) { console.warn(e); });
  }

  async function startApp(modus) {
    rot.className = "laster-side";
    erstatt(rot, el("div", { class: "laster-skjerm", role: "status" },
      el("img", { src: "/assets/symbol-negativ.svg", alt: "", width: "116", height: "116" }),
      el("p", null, modus === "demo" ? "Åpner demo …" : "Henter data fra OneDrive …")));
    try {
      await Store.start(modus);
    } catch (e) {
      console.error(e);
      erstatt(rot, el("main", { class: "login" }, el("div", { class: "login-kort" },
        el("img", { class: "login-logo", src: "/assets/logo-negativ.svg", alt: "Advokat Geir Frøholm AS", width: "500", height: "148" }),
        el("h1", null, "Kunne ikke hente data"),
        el("p", { class: "login-melding" }, feilTekst(e)),
        el("div", { class: "login-knapper" },
          el("button", { type: "button", class: "knapp messing", onclick: function () { startApp(modus); } }, "Prøv igjen"),
          el("button", { type: "button", class: "knapp lys", onclick: function () { avslutt(null); } }, modus === "demo" ? "Tilbake" : "Logg ut")))));
      rot.className = "login-side";
      return;
    }
    byggSkall(modus);
    avlyttStore = Store.lytt(oppdaterAlt);
    Store.paaMelding(function (tekst, type) { toast(tekst, type); });
    oppdaterVarsler();
    gaaTil("oversikt", { ikkeFokus: true });
    Auth.startInaktivitet(function () { avslutt("Du ble logget ut etter 30 minutter uten aktivitet."); });
    document.addEventListener("visibilitychange", vedSynlig);
  }

  function avslutt(melding) {
    var varDemo = erDemo();
    Auth.stoppInaktivitet();
    document.removeEventListener("visibilitychange", vedSynlig);
    if (avlyttStore) avlyttStore();
    document.querySelectorAll("dialog").forEach(function (d) { d.remove(); });
    Store.stopp();
    visning = null;
    if (varDemo || !Auth.konto()) { visLogin(melding); return; }
    tom(rot);
    Auth.logout(melding);
  }

  // Hurtigtast «T» for ny føring
  document.addEventListener("keydown", function (e) {
    if (!Store.modus() || e.ctrlKey || e.metaKey || e.altKey) return;
    var tag = (e.target && e.target.tagName) || "";
    if (/^(INPUT|TEXTAREA|SELECT)$/.test(tag) || (e.target && e.target.isContentEditable)) return;
    if (document.querySelector("dialog[open]")) return;
    if (e.key === "t" || e.key === "T") { e.preventDefault(); hurtigforing(); }
    if (e.key === "u" || e.key === "U") { e.preventDefault(); hurtigforing({ type: "utlegg" }); }
  });

  // Rydd opp lyttere for stoppeklokke når visningen byttes
  var opprinneligGaaTil = gaaTil;
  gaaTil = function (id, opts) {
    if (visning && visning.fjern) visning.fjern();
    opprinneligGaaTil(id, opts);
  };

  async function boot() {
    var melding = Auth.hentMelding();
    if (Auth.konfigurert() && location.hash !== "#demo") {
      try {
        var konto = await Auth.init();
        if (konto) { await startApp("onedrive"); return; }
      } catch (e) {
        console.error(e);
        melding = "Innloggingen feilet: " + feilTekst(e);
      }
    }
    visLogin(melding);
  }

  window.addEventListener("hashchange", function () {
    if (!Store.modus() && rot.classList.contains("login-side")) visLogin(null);
  });

  boot();
})();
