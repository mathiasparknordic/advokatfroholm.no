/*!
 * Timeføring – Advokat Geir Frøholm AS
 * © 2026 Mathias Frøholm. Alle rettigheter forbeholdt.
 * Kopiering, endring eller gjenbruk uten skriftlig tillatelse er ikke tillatt.
 */
/*
 * Skanning av kvitteringer, alt i nettleseren. Global: window.Skann
 *
 *  - finnHjorner(canvas)          -> [{x,y} x4] (øverst venstre, øverst høyre, nederst høyre, nederst venstre)
 *  - rettOpp(canvas, hjorner, maks) -> canvas der kvitteringen er rettet opp til et rektangel
 *  - tolk(canvas, vedFramdrift)   -> Promise<{ tekst, belop, dato, mva, sted }>
 *  - lesTekst(tekst)              -> { belop, dato, mva, sted } (ren tekstanalyse, testbar)
 *
 * Tekstlesingen bruker Tesseract (åpen kildekode, ligger i vendor/tesseract/). Bildet
 * sendes aldri ut av nettleseren.
 */
(function () {
  "use strict";

  // ---------------------------------------------------------------- kantfinning
  /**
   * Finner kvitteringen som det største lyse feltet i bildet. Fungerer best når
   * kvitteringen ligger på et mørkere underlag. Treffer den ikke, får man en ramme
   * litt innenfor bildekanten, og hjørnene kan dras for hånd.
   */
  function finnHjorner(kilde) {
    var W = kilde.width, H = kilde.height;
    var sk = Math.min(1, 360 / Math.max(W, H));
    var w = Math.max(8, Math.round(W * sk)), h = Math.max(8, Math.round(H * sk));
    var c = document.createElement("canvas");
    c.width = w; c.height = h;
    var ctx = c.getContext("2d", { willReadFrequently: true });
    ctx.drawImage(kilde, 0, 0, w, h);
    var px = ctx.getImageData(0, 0, w, h).data;
    var n = w * h, gra = new Float32Array(n), i, x, y;
    for (i = 0; i < n; i++) gra[i] = 0.299 * px[i * 4] + 0.587 * px[i * 4 + 1] + 0.114 * px[i * 4 + 2];

    // Utjevning (boksfilter 5x5) så tekst på kvitteringen ikke deler opp flaten
    var glatt = boksfilter(gra, w, h, 2);

    // Otsu-terskel
    var hist = new Array(256).fill(0);
    for (i = 0; i < n; i++) hist[Math.min(255, glatt[i] | 0)]++;
    var sum = 0; for (i = 0; i < 256; i++) sum += i * hist[i];
    var sB = 0, wB = 0, best = 0, terskel = 128;
    for (i = 0; i < 256; i++) {
      wB += hist[i]; if (!wB) continue;
      var wF = n - wB; if (!wF) break;
      sB += i * hist[i];
      var mB = sB / wB, mF = (sum - sB) / wF;
      var v = wB * wF * (mB - mF) * (mB - mF);
      if (v > best) { best = v; terskel = i; }
    }
    var lys = new Uint8Array(n);
    for (i = 0; i < n; i++) lys[i] = glatt[i] > terskel ? 1 : 0;

    // Største sammenhengende lyse felt
    var merke = new Int32Array(n), stabel = new Int32Array(n), nr = 0, bestNr = 0, bestAnt = 0;
    for (i = 0; i < n; i++) {
      if (!lys[i] || merke[i]) continue;
      nr++; var topp = 0, ant = 0; stabel[topp++] = i; merke[i] = nr;
      while (topp) {
        var p = stabel[--topp]; ant++;
        var px0 = p % w, py0 = (p - px0) / w;
        if (px0 > 0 && lys[p - 1] && !merke[p - 1]) { merke[p - 1] = nr; stabel[topp++] = p - 1; }
        if (px0 < w - 1 && lys[p + 1] && !merke[p + 1]) { merke[p + 1] = nr; stabel[topp++] = p + 1; }
        if (py0 > 0 && lys[p - w] && !merke[p - w]) { merke[p - w] = nr; stabel[topp++] = p - w; }
        if (py0 < h - 1 && lys[p + w] && !merke[p + w]) { merke[p + w] = nr; stabel[topp++] = p + w; }
      }
      if (ant > bestAnt) { bestAnt = ant; bestNr = nr; }
    }

    var reserve = standardHjorner(W, H);
    var andel = bestAnt / n;
    if (!bestNr || andel < 0.06 || andel > 0.93) return { hjorner: reserve, funnet: false };

    // Feltet må ikke dekke nesten hele kanten rundt bildet (da er det underlaget som er lyst)
    var kant = 0, kantAnt = 0;
    for (x = 0; x < w; x++) { kantAnt += 2; if (merke[x] === bestNr) kant++; if (merke[(h - 1) * w + x] === bestNr) kant++; }
    for (y = 0; y < h; y++) { kantAnt += 2; if (merke[y * w] === bestNr) kant++; if (merke[y * w + w - 1] === bestNr) kant++; }
    if (kant / kantAnt > 0.55) return { hjorner: reserve, funnet: false };

    // Hjørner: ytterpunktene langs diagonalene
    var tl = null, tr = null, br = null, bl = null, minS = Infinity, maksS = -Infinity, minD = Infinity, maksD = -Infinity;
    for (y = 0; y < h; y++) for (x = 0; x < w; x++) {
      if (merke[y * w + x] !== bestNr) continue;
      var s = x + y, d = x - y;
      if (s < minS) { minS = s; tl = { x: x, y: y }; }
      if (s > maksS) { maksS = s; br = { x: x, y: y }; }
      if (d > maksD) { maksD = d; tr = { x: x, y: y }; }
      if (d < minD) { minD = d; bl = { x: x, y: y }; }
    }
    var hj = [tl, tr, br, bl].map(function (q) { return { x: Math.round((q.x + 0.5) / sk), y: Math.round((q.y + 0.5) / sk) }; });
    if (areal(hj) < 0.04 * W * H) return { hjorner: reserve, funnet: false };
    return { hjorner: hj, funnet: true };
  }

  function standardHjorner(W, H) {
    var mx = Math.round(W * 0.06), my = Math.round(H * 0.06);
    return [{ x: mx, y: my }, { x: W - mx, y: my }, { x: W - mx, y: H - my }, { x: mx, y: H - my }];
  }

  function boksfilter(a, w, h, r) {
    var tmp = new Float32Array(w * h), ut = new Float32Array(w * h), x, y, k, s, c;
    for (y = 0; y < h; y++) for (x = 0; x < w; x++) {
      s = 0; c = 0;
      for (k = -r; k <= r; k++) { var xx = x + k; if (xx >= 0 && xx < w) { s += a[y * w + xx]; c++; } }
      tmp[y * w + x] = s / c;
    }
    for (y = 0; y < h; y++) for (x = 0; x < w; x++) {
      s = 0; c = 0;
      for (k = -r; k <= r; k++) { var yy = y + k; if (yy >= 0 && yy < h) { s += tmp[yy * w + x]; c++; } }
      ut[y * w + x] = s / c;
    }
    return ut;
  }

  function areal(p) {
    var a = 0;
    for (var i = 0; i < p.length; i++) { var j = (i + 1) % p.length; a += p[i].x * p[j].y - p[j].x * p[i].y; }
    return Math.abs(a) / 2;
  }

  function avst(a, b) { return Math.hypot(a.x - b.x, a.y - b.y); }

  // ---------------------------------------------------------------- perspektivretting
  /** Løser 8x8-ligningssystem (Gauss med pivotering). */
  function los(A, b) {
    var n = b.length, i, j, k;
    for (i = 0; i < n; i++) {
      var maks = i;
      for (k = i + 1; k < n; k++) if (Math.abs(A[k][i]) > Math.abs(A[maks][i])) maks = k;
      var t = A[i]; A[i] = A[maks]; A[maks] = t; t = b[i]; b[i] = b[maks]; b[maks] = t;
      if (Math.abs(A[i][i]) < 1e-12) return null;
      for (k = i + 1; k < n; k++) {
        var f = A[k][i] / A[i][i];
        for (j = i; j < n; j++) A[k][j] -= f * A[i][j];
        b[k] -= f * b[i];
      }
    }
    var x = new Array(n);
    for (i = n - 1; i >= 0; i--) { var s = b[i]; for (j = i + 1; j < n; j++) s -= A[i][j] * x[j]; x[i] = s / A[i][i]; }
    return x;
  }

  /** Homografi som avbilder punktene fra[] på til[] (4 punkter hver). */
  function homografi(fra, til) {
    var A = [], b = [];
    for (var i = 0; i < 4; i++) {
      var x = fra[i].x, y = fra[i].y, u = til[i].x, v = til[i].y;
      A.push([x, y, 1, 0, 0, 0, -u * x, -u * y]); b.push(u);
      A.push([0, 0, 0, x, y, 1, -v * x, -v * y]); b.push(v);
    }
    var h = los(A, b);
    return h ? h.concat([1]) : null;
  }

  /** Retter opp firkanten hjorner[] i kilde til et rektangel. Lengste side blir maks piksler. */
  function rettOpp(kilde, hj, maks) {
    maks = maks || 1400;
    var bredde = Math.max(avst(hj[0], hj[1]), avst(hj[3], hj[2]));
    var hoyde = Math.max(avst(hj[0], hj[3]), avst(hj[1], hj[2]));
    var sk = Math.min(1, maks / Math.max(bredde, hoyde));
    var w = Math.max(1, Math.round(bredde * sk)), h = Math.max(1, Math.round(hoyde * sk));
    var W = kilde.width, H = kilde.height;
    var kctx = kilde.getContext("2d", { willReadFrequently: true });
    var src = kctx.getImageData(0, 0, W, H).data;
    var ut = document.createElement("canvas");
    ut.width = w; ut.height = h;
    var uctx = ut.getContext("2d");
    var img = uctx.createImageData(w, h), d = img.data;
    var m = homografi([{ x: 0, y: 0 }, { x: w, y: 0 }, { x: w, y: h }, { x: 0, y: h }], hj);
    if (!m) throw new Error("Hjørnene danner ikke en gyldig firkant.");
    for (var y = 0; y < h; y++) {
      for (var x = 0; x < w; x++) {
        var X = x + 0.5, Y = y + 0.5;
        var z = m[6] * X + m[7] * Y + m[8];
        var sx = (m[0] * X + m[1] * Y + m[2]) / z - 0.5;
        var sy = (m[3] * X + m[4] * Y + m[5]) / z - 0.5;
        var o = (y * w + x) * 4;
        if (sx < 0 || sy < 0 || sx > W - 1 || sy > H - 1) { d[o] = d[o + 1] = d[o + 2] = 255; d[o + 3] = 255; continue; }
        var x0 = sx | 0, y0 = sy | 0, x1 = Math.min(W - 1, x0 + 1), y1 = Math.min(H - 1, y0 + 1);
        var fx = sx - x0, fy = sy - y0;
        var i00 = (y0 * W + x0) * 4, i10 = (y0 * W + x1) * 4, i01 = (y1 * W + x0) * 4, i11 = (y1 * W + x1) * 4;
        for (var k = 0; k < 3; k++) {
          var a = src[i00 + k] + (src[i10 + k] - src[i00 + k]) * fx;
          var b = src[i01 + k] + (src[i11 + k] - src[i01 + k]) * fx;
          d[o + k] = a + (b - a) * fy;
        }
        d[o + 3] = 255;
      }
    }
    uctx.putImageData(img, 0, 0);
    return ut;
  }

  // ---------------------------------------------------------------- tekstlesing
  var arbeider = null;   // Promise<Tesseract.Worker>
  var STI = "vendor/tesseract/";

  function stotterSimd() {
    try {
      return WebAssembly.validate(new Uint8Array([0, 97, 115, 109, 1, 0, 0, 0, 1, 5, 1, 96, 0, 1, 123, 3, 2, 1, 0, 10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11]));
    } catch (e) { return false; }
  }

  function lastSkript(src) {
    if (typeof Tesseract !== "undefined") return Promise.resolve();
    return new Promise(function (ok, feil) {
      var s = document.createElement("script");
      s.src = src; s.onload = function () { ok(); };
      s.onerror = function () { feil(new Error("Tekstlesingen kunne ikke lastes. Sjekk nettet og prøv igjen.")); };
      document.head.appendChild(s);
    });
  }

  function hentArbeider(vedFramdrift) {
    if (arbeider) return arbeider;
    var base = new URL(STI, location.href).href;
    arbeider = lastSkript(base + "tesseract.min.js").then(function () { return Tesseract.createWorker("nor", 1, {
      workerPath: base + "worker.min.js",
      corePath: base + (stotterSimd() ? "tesseract-core-simd-lstm.wasm.js" : "tesseract-core-lstm.wasm.js"),
      langPath: base,
      workerBlobURL: false,
      cacheMethod: "write",
      logger: function (m) { if (vedFramdrift && m && typeof m.progress === "number") vedFramdrift(m.status, m.progress); }
    }); }).catch(function (e) { arbeider = null; throw e; });
    return arbeider;
  }

  /** Gråtone + forsterket kontrast gir bedre treff på bleke kvitteringer. */
  function forbered(kilde) {
    var sk = Math.min(2, 1600 / Math.max(kilde.width, kilde.height));
    var w = Math.round(kilde.width * sk), h = Math.round(kilde.height * sk);
    var c = document.createElement("canvas");
    c.width = w; c.height = h;
    var ctx = c.getContext("2d", { willReadFrequently: true });
    ctx.drawImage(kilde, 0, 0, w, h);
    var img = ctx.getImageData(0, 0, w, h), d = img.data, i, lav = 255, hoy = 0;
    var g = new Uint8ClampedArray(w * h);
    for (i = 0; i < w * h; i++) { g[i] = 0.299 * d[i * 4] + 0.587 * d[i * 4 + 1] + 0.114 * d[i * 4 + 2]; }
    var hist = new Array(256).fill(0); for (i = 0; i < g.length; i++) hist[g[i]]++;
    var acc = 0; for (i = 0; i < 256; i++) { acc += hist[i]; if (acc > g.length * 0.02) { lav = i; break; } }
    acc = 0; for (i = 255; i >= 0; i--) { acc += hist[i]; if (acc > g.length * 0.02) { hoy = i; break; } }
    var spenn = Math.max(1, hoy - lav);
    for (i = 0; i < g.length; i++) { var v = (g[i] - lav) * 255 / spenn; d[i * 4] = d[i * 4 + 1] = d[i * 4 + 2] = v; }
    ctx.putImageData(img, 0, 0);
    return c;
  }

  async function tolk(kilde, vedFramdrift) {
    var w = await hentArbeider(vedFramdrift);
    var r = await w.recognize(forbered(kilde));
    var tekst = (r && r.data && r.data.text) || "";
    var funn = lesTekst(tekst);
    funn.tekst = tekst;
    return funn;
  }

  // ---------------------------------------------------------------- tekstanalyse
  var BELOP_RE = /(?:^|[^\d])(\d{1,3}(?:[ .\u00a0]\d{3})+|\d{1,6})\s?[,.]\s?(\d{2})(?!\d)/g;

  function belopIList(linje) {
    var ut = [], m;
    BELOP_RE.lastIndex = 0;
    while ((m = BELOP_RE.exec(linje))) {
      var v = Number(m[1].replace(/[ .\u00a0]/g, "") + "." + m[2]);
      if (isFinite(v)) ut.push(v);
    }
    return ut;
  }

  function normaliser(t) {
    return String(t || "")
      .replace(/[Oo](?=\d)|(?<=\d)[Oo]/g, "0")
      .replace(/(?<=\d)[lI|](?=\d)/g, "1");
  }

  function lesTekst(raa) {
    var linjer = normaliser(raa).split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean);
    var ut = { belop: null, dato: null, mva: null, sted: null };

    // Beløp: prioriterte stikkord, nederste treff vinner innen samme prioritet
    var ORD = [
      { re: /(å|a)\s*betale|totalt|total\b|tot\.?\s*(kr|nok)|sum\s*(kr|nok|inkl|å\s*betale)|betalt|til\s*gode/i, prio: 3 },
      { re: /\bsum\b|\bbeløp\b|\bbelop\b|\bkr\b|\bnok\b/i, prio: 2 },
      { re: /bankkort|visa|mastercard|kort|vipps|kontant|bax/i, prio: 1 }
    ];
    var IKKE = /subtotal|delsum|mva|moms|grunnlag|netto|eks\.?|rabatt|veksel|tilbake|org|tlf|telefon|kvittering\s*nr|ref/i;
    var kandidat = null;
    linjer.forEach(function (l, idx) {
      if (IKKE.test(l)) return;
      var b = belopIList(l);
      if (!b.length) {
        // Stikkordet på én linje og beløpet på neste
        var neste = linjer[idx + 1];
        if (neste && !IKKE.test(neste)) b = belopIList(neste);
        if (!b.length) return;
      }
      var v = b[b.length - 1];
      if (v <= 0 || v > 500000) return;
      ORD.forEach(function (o) {
        if (o.re.test(l) && (!kandidat || o.prio > kandidat.prio || (o.prio === kandidat.prio && idx > kandidat.idx))) kandidat = { v: v, prio: o.prio, idx: idx };
      });
    });
    if (kandidat) ut.belop = kandidat.v;
    else {
      var alle = [];
      linjer.forEach(function (l) { if (!/org|tlf|telefon|ref/i.test(l)) alle = alle.concat(belopIList(l)); });
      alle = alle.filter(function (v) { return v > 0 && v <= 500000; });
      if (alle.length) ut.belop = Math.max.apply(null, alle);
    }

    // MVA: summen på linjer som nevner mva/moms
    linjer.forEach(function (l) {
      if (!/mva|moms/i.test(l) || /grunnlag|eks|netto/i.test(l) && !/mva\s*(kr|beløp)/i.test(l)) return;
      var b = belopIList(l);
      if (!b.length) return;
      var v = b[b.length - 1];
      if (ut.belop != null && v >= ut.belop) return;
      if (v > 0) ut.mva = ut.mva == null || v > ut.mva ? v : ut.mva;
    });

    // Dato
    var idag = new Date(); idag.setHours(23, 59, 59, 0);
    var tidligst = new Date(idag.getFullYear() - 2, idag.getMonth(), idag.getDate());
    var datoer = [];
    var tekst = linjer.join("\n");
    var re1 = /(?:^|[^\d])(\d{1,2})\s?[.\/-]\s?(\d{1,2})\s?[.\/-]\s?(\d{4}|\d{2})(?!\d)/g, m;
    while ((m = re1.exec(tekst))) datoer.push([Number(m[3].length === 2 ? "20" + m[3] : m[3]), Number(m[2]), Number(m[1])]);
    var re2 = /(?:^|[^\d])(20\d{2})-(\d{2})-(\d{2})(?!\d)/g;
    while ((m = re2.exec(tekst))) datoer.push([Number(m[1]), Number(m[2]), Number(m[3])]);
    for (var i = 0; i < datoer.length; i++) {
      var a = datoer[i][0], mn = datoer[i][1], dg = datoer[i][2];
      if (mn < 1 || mn > 12 || dg < 1 || dg > 31) continue;
      var dt = new Date(a, mn - 1, dg);
      if (dt.getMonth() !== mn - 1 || dt > idag || dt < tidligst) continue;
      ut.dato = a + "-" + String(mn).padStart(2, "0") + "-" + String(dg).padStart(2, "0");
      break;
    }

    // Sted: første linje med minst tre bokstaver i strekk, som ikke er tall/adresse-støy
    for (var j = 0; j < Math.min(linjer.length, 6); j++) {
      var l = linjer[j].replace(/[^\p{L}\d &.,'-]/gu, "").trim();
      if (/\p{L}{3,}/u.test(l) && !/kvittering|salgskvittering|org|tlf|www|http|@/i.test(l) && l.length <= 40) { ut.sted = l; break; }
    }
    return ut;
  }

  window.Skann = { finnHjorner: finnHjorner, standardHjorner: standardHjorner, rettOpp: rettOpp, tolk: tolk, lesTekst: lesTekst };
})();
