/*!
 * Timeføring – Advokat Geir Frøholm AS
 * © 2026 Mathias Frøholm. Alle rettigheter forbeholdt.
 * Kopiering, endring eller gjenbruk uten skriftlig tillatelse er ikke tillatt.
 */
/*
 * Rapport – timer og beløp per klient, sak eller måned for en periode, med sammenligning mot samme periode i fjor.
 * Hentet fra produktversjonen (timeforing-system, js/rapport.js) og tilpasset denne appen.
 * Ren modul uten Store: data og innstillinger sendes inn.
 *
 * Beløpene kommer fra Faktura.grunnlag (excel.js), linje for linje, så rapporten aldri viser andre tall enn
 * Excel-grunnlaget: hele øre, satsen lagret på linja (ellers sakens timepris), ikke-fakturerbare timer = 0 kr.
 * «Fakturert» betyr sendt til regnskap (linja ligger i en batch med «sendt»), som ellers i appen.
 *
 *   Rapport.periode(type, idag)   -> { fra, til }   type: maaned | forrigeMaaned | kvartal | hittilIAar | iFjor
 *   Rapport.ifjor({ fra, til })   -> samme periode ett år før (29.02 → 28.02, månedsslutt → månedsslutt)
 *   Rapport.lag(data, innst, opt) -> { periode, forrige, rader, sum, sumForrige, linjer }
 *     opt: { fra, til, grupper: "kunde"|"sak"|"maaned", filter: { kundeId, sakId, status: "alle"|"fakturert"|"ufakturert" }, sammenlign: bool }
 */
(function (root) {
  "use strict";

  function L(x, v) { return root.Konfig && root.Konfig.L ? root.Konfig.L(x, v) : x; }
  function T(x, v) { return root.Konfig && root.Konfig.T ? root.Konfig.T(x, v) : x; }
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function str(y, m, d) { return y + "-" + pad(m) + "-" + pad(d); }
  function sisteDag(y, m) { return new Date(y, m, 0).getDate(); }   // m: 1–12
  function gyldig(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || "")); }

  // ---------- Perioder ----------
  function periode(type, idag) {
    var y = +idag.slice(0, 4), m = +idag.slice(5, 7);
    switch (type) {   // sprak-ok: interne nøkler
      case "maaned": return { fra: str(y, m, 1), til: str(y, m, sisteDag(y, m)) };
      case "forrigeMaaned": { var fy = m === 1 ? y - 1 : y, fm = m === 1 ? 12 : m - 1; return { fra: str(fy, fm, 1), til: str(fy, fm, sisteDag(fy, fm)) }; }
      case "kvartal": { var k = Math.floor((m - 1) / 3) * 3 + 1; return { fra: str(y, k, 1), til: str(y, k + 2, sisteDag(y, k + 2)) }; }
      case "iFjor": return { fra: str(y - 1, 1, 1), til: str(y - 1, 12, 31) };
      default: return { fra: str(y, 1, 1), til: idag };   // hittilIAar
    }
  }
  function ettAarFor(s) {
    var y = +s.slice(0, 4) - 1, m = +s.slice(5, 7), d = +s.slice(8, 10);
    var maks = sisteDag(y, m);
    if (d === sisteDag(y + 1, m)) d = maks;   // månedsslutt følger månedsslutt
    return str(y, m, Math.min(d, maks));
  }
  function ifjor(p) { return { fra: ettAarFor(p.fra), til: ettAarFor(p.til) }; }

  // ---------- Normaltid (som Tripletex: arbeidsdager × timer per dag, minus fravær) ----------
  /** Første påskedag (gregoriansk, Meeus/Jones/Butcher). */
  function paaske(y) {
    var a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25),
        g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4,
        l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
    var mnd = Math.floor((h + l - 7 * m + 114) / 31), dag = ((h + l - 7 * m + 114) % 31) + 1;
    return new Date(y, mnd - 1, dag);
  }
  function datoStr(d) { return str(d.getFullYear(), d.getMonth() + 1, d.getDate()); }
  function pluss(d, n) { return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n); }
  var helligCache = {};
  /** Helligdager som faller på hverdager og ikke er arbeidsdager. NO: offentlige høytidsdager. DE: landsdekkende helligdager. */
  function helligdager(land, y) {
    var k = land + y;
    if (helligCache[k]) return helligCache[k];
    var p = paaske(y), ut = {};
    var liste = land === "DE"
      ? [str(y, 1, 1), datoStr(pluss(p, -2)), datoStr(pluss(p, 1)), str(y, 5, 1), datoStr(pluss(p, 39)), datoStr(pluss(p, 50)), str(y, 10, 3), str(y, 12, 25), str(y, 12, 26)]
      : land === "NO" ? [str(y, 1, 1), datoStr(pluss(p, -3)), datoStr(pluss(p, -2)), datoStr(pluss(p, 1)), str(y, 5, 1), str(y, 5, 17), datoStr(pluss(p, 39)), datoStr(pluss(p, 50)), str(y, 12, 25), str(y, 12, 26)]
      : [];
    liste.forEach(function (x) { ut[x] = true; });
    return (helligCache[k] = ut);
  }
  /** Antall arbeidsdager (man–fre, ikke helligdag) fra og med fra til og med til. */
  function arbeidsdager(fra, til, land) {
    if (!gyldig(fra) || !gyldig(til) || fra > til) return 0;
    var d = new Date(+fra.slice(0, 4), +fra.slice(5, 7) - 1, +fra.slice(8, 10)), n = 0;
    for (var s = datoStr(d); s <= til; d = pluss(d, 1), s = datoStr(d)) {
      var u = d.getDay();
      if (u !== 0 && u !== 6 && !helligdager(land, d.getFullYear())[s]) n++;
    }
    return n;
  }

  // ---------- Rapport ----------
  function tom(nokkel, navn) {
    return { nokkel: nokkel, navn: navn, under: "", timer: 0, fakt: 0, fravaer: 0, normaltid: null, honorarOre: 0, utleggOre: 0, km: 0, fakturertOre: 0, ufakturertOre: 0, antall: 0 };
  }
  function ferdig(r) {
    var honorar = r.honorarOre / 100, utlegg = r.utleggOre / 100;
    return {
      nokkel: r.nokkel, navn: r.navn, under: r.under, sakId: r.sakId || null, kundeId: r.kundeId || null,
      timer: Math.round(r.timer * 100) / 100, fakturerbareTimer: Math.round(r.fakt * 100) / 100,
      honorar: honorar, utlegg: utlegg, grunnlag: (r.honorarOre + r.utleggOre) / 100, km: Math.round(r.km * 10) / 10,
      fakturert: r.fakturertOre / 100, ufakturert: r.ufakturertOre / 100, antall: r.antall,
      faktAndel: r.timer ? r.fakt / r.timer : null,
      fravaer: Math.round(r.fravaer * 100) / 100,
      normaltid: r.normaltid == null ? null : Math.round(r.normaltid * 100) / 100,
      // Faktureringsgrad = fakturerbare timer ÷ (normaltid − fravær)
      faktGrad: r.normaltid == null || r.normaltid - r.fravaer <= 0 ? null : r.fakt / (r.normaltid - r.fravaer),
      effektivTimepris: r.timer ? Math.round(r.honorarOre / r.timer) / 100 : null
    };
  }

  /** Regner én periode. Gir { rader, sum, linjer }. */
  function regn(data, innst, opt, fra, til, medRader) {
    var F = root.Faktura;
    if (!F || !F.grunnlag) throw new Error(L("Faktureringsmodulen er ikke lastet"));
    var f = opt.filter || {};
    var saker = {}, kunder = {}, sendt = {};
    (data.saker || []).forEach(function (s) { saker[s.id] = s; });
    (data.kunder || []).forEach(function (k) { kunder[k.id] = k; });
    (data.batcher || []).forEach(function (b) { if (b && b.sendt) sendt[b.id] = true; });
    function erFakturert(l) { return !!(l.batchId && sendt[l.batchId]); }
    var eier = opt.eier || function (l) { return l.brukerId || ""; };
    function velg(l) {
      if (!l || !l.dato || l.dato < fra || l.dato > til) return false;
      if (opt.med && !opt.med(l)) return false;
      var sak = saker[l.sakId];
      if (f.sakId && l.sakId !== f.sakId) return false;
      if (f.kundeId && (!sak || sak.kundeId !== f.kundeId)) return false;
      if (f.brukerId && eier(l) !== f.brukerId) return false;
      if (f.status === "fakturert" && !erFakturert(l)) return false;   // sprak-ok
      if (f.status === "ufakturert" && erFakturert(l)) return false;   // sprak-ok
      return true;
    }
    var timer = (data.timer || []).filter(velg), utlegg = (data.utlegg || []).filter(velg);
    var status = { t: {}, u: {} };
    timer.forEach(function (x) { status.t[x.id] = erFakturert(x); });
    utlegg.forEach(function (x) { status.u[x.id] = erFakturert(x); });
    // Excel-grunnlaget for nøyaktig disse linjene (batchId nullstilt, så alle tas med).
    var g = F.grunnlag(Object.assign({}, data, {
      timer: timer.map(function (x) { return Object.assign({}, x, { batchId: null }); }),
      utlegg: utlegg.map(function (x) { return Object.assign({}, x, { batchId: null }); }),
      batcher: []
    }), innst);

    var grupper = {}, rekke = [];
    var sum = tom("", L("Sum"));
    var grupperEtter = opt.grupper || "kunde";
    function gruppeFor(l, type) {
      var sak = saker[l.sakId], kunde = sak && kunder[sak.kundeId];
      var nokkel, navn, under = "";
      switch (grupperEtter) {   // sprak-ok: interne nøkler
        case "sak": nokkel = l.sakId || ""; navn = sak ? ((sak.saksnr ? sak.saksnr + " " : "") + sak.navn) : "(ukjent sak)"; under = kunde ? kunde.navn : ""; break;
        case "bruker": nokkel = eier(l) || ""; navn = (opt.brukerNavn && opt.brukerNavn(nokkel)) || L("(ukjent bruker)"); break;
        case "aktivitet":
          if (type !== "time" && type !== "fravaer") { nokkel = "~" + type; navn = type === "fastpris" ? L("Fastpris") : L("Utlegg og kjøring"); }
          else { nokkel = l.aktivitet || ""; navn = l.aktivitetNavn || L("(uten aktivitet)"); }
          break;
        case "maaned": nokkel = l.dato.slice(0, 7); navn = nokkel; break;
        default: nokkel = sak ? sak.kundeId || "" : ""; navn = kunde ? kunde.navn : "(ukjent klient)";
      }
      if (!grupper[nokkel]) {
        grupper[nokkel] = tom(nokkel, navn);
        grupper[nokkel].under = under;
        if (grupperEtter === "sak") { grupper[nokkel].sakId = l.sakId || null; grupper[nokkel].kundeId = sak ? sak.kundeId : null; }
        if (grupperEtter === "kunde") grupper[nokkel].kundeId = nokkel || null;
        rekke.push(nokkel);
      }
      return grupper[nokkel];
    }
    var linjer = [];
    function legg(l, type, ore, fakturert, sats) {
      var mal = medRader ? [gruppeFor(l, type), sum] : [sum];
      mal.forEach(function (r) {
        r.antall++;
        if (type === "fravaer") r.fravaer += Number(l.timer) || 0;
        else if (type === "time") { r.timer += Number(l.timer) || 0; if (l.fakturerbar !== false) r.fakt += Number(l.timer) || 0; r.honorarOre += ore; }
        else if (type === "fastpris") r.honorarOre += ore;
        else { r.utleggOre += ore; if (l.km) r.km += Number(l.km) || 0; }
        if (fakturert) r.fakturertOre += ore; else r.ufakturertOre += ore;
      });
      linjer.push({ type: type, linje: l, belop: ore / 100, fakturert: fakturert, sats: sats == null ? null : sats });
    }
    function ore(kr) { return Math.round((Number(kr) || 0) * 100); }
    // Orden: timer, fastpris, utlegg – sortert som i Excel-grunnlaget.
    var fravaerAkt = {};
    (opt.aktiviteter || data.aktiviteter || []).forEach(function (a) { if (a && a.fravaer) fravaerAkt[a.id] = true; });
    g.linjer.timer.forEach(function (x) { legg(x.linje, fravaerAkt[x.linje.aktivitet] ? "fravaer" : "time", ore(x.belop), status.t[x.linje.id], x.sats); });
    (g.linjer.fastpris || []).forEach(function (x) { legg(x.linje, "fastpris", ore(x.belop), status.u[x.linje.id]); });
    g.linjer.utlegg.forEach(function (x) { legg(x.linje, x.linje.km ? "km" : "utlegg", ore(x.belop), status.u[x.linje.id]); });

    // Normaltid for brukerne det gjelder (opt.normaltid.brukere), bare fram til i dag.
    var nt = opt.normaltid;
    if (nt && Array.isArray(nt.brukere)) {
      var slutt = nt.idag && nt.idag < til ? nt.idag : til;
      // Uten startdato teller normaltiden fra brukerens første føring (ellers får en ny kunde midt i året en kunstig lav grad).
      var forste = {};
      (data.timer || []).forEach(function (x) {
        if (!x || !x.dato) return;
        var k = nt.enBruker ? nt.brukere[0].id : eier(x);   // én bruker (solo, lokal): alle linjer er hans
        if (!forste[k] || x.dato < forste[k]) forste[k] = x.dato;
      });
      sum.normaltid = 0;
      nt.brukere.forEach(function (b) {
        var start = gyldig(b.start) ? b.start : forste[b.id];
        var dager = start ? arbeidsdager(start > fra ? start : fra, slutt, nt.land || "NO") : 0;
        var timerPerUke = b.uketimer == null ? (nt.standard == null ? 37.5 : nt.standard) : b.uketimer;
        var n = dager * (Number(timerPerUke) || 0) / 5;
        sum.normaltid += n;
        if (medRader && grupperEtter === "bruker") {
          if (!grupper[b.id]) { grupper[b.id] = tom(b.id, (opt.brukerNavn && opt.brukerNavn(b.id)) || L("(ukjent bruker)")); rekke.push(b.id); }
          grupper[b.id].normaltid = n;
        }
      });
    }
    var rader = rekke.map(function (k) { return ferdig(grupper[k]); });
    if (grupperEtter === "maaned") rader.sort(function (a, b) { return a.nokkel < b.nokkel ? -1 : 1; });
    else rader.sort(function (a, b) { return (b.grunnlag - a.grunnlag) || (b.timer - a.timer) || String(a.navn).localeCompare(String(b.navn), "nb"); });
    return { rader: rader, sum: ferdig(sum), linjer: linjer, mva: g.sum.mva };
  }

  function lag(data, innst, opt) {
    opt = opt || {};
    if (!gyldig(opt.fra) || !gyldig(opt.til)) throw new Error(L("Velg en gyldig periode."));
    if (opt.fra > opt.til) throw new Error(L("Fra-datoen må være før til-datoen."));
    var naa = regn(data || {}, innst, opt, opt.fra, opt.til, true);
    var forrige = null, sumForrige = null;
    if (opt.sammenlign) {
      forrige = ifjor({ fra: opt.fra, til: opt.til });
      sumForrige = regn(data || {}, innst, opt, forrige.fra, forrige.til, false).sum;
    }
    return { periode: { fra: opt.fra, til: opt.til }, forrige: forrige, rader: naa.rader, sum: naa.sum, sumForrige: sumForrige, linjer: naa.linjer, mva: naa.mva, grupper: opt.grupper || "kunde" };
  }

  /** Endring i prosent (0,12 = +12 %), eller null når det ikke finnes noe å sammenligne med. */
  function endring(naa, forrige) { return forrige ? (naa - forrige) / Math.abs(forrige) : null; }

  root.Rapport = { periode: periode, ifjor: ifjor, lag: lag, endring: endring, arbeidsdager: arbeidsdager, helligdager: helligdager };
})(typeof window !== "undefined" ? window : this);
