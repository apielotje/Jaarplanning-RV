/* Xlsx lezen zonder bibliotheken: zip uitpakken (DecompressionStream), XML lezen (eigen kleine lezer) en per cel de
 * tekst, de stukjes opmaak (rood/zwart per stuk tekst), de vulkleur en de letterkleur teruggeven.
 * Draait in de extensie en in Node (tools/test.js); geen DOM nodig.
 */
(function (root) {
  'use strict';

  /* ---------- zip ---------- */

  async function unzip(buffer) {
    const dv = new DataView(buffer), u8 = new Uint8Array(buffer);
    if (u8.length < 22 || dv.getUint32(0, true) !== 0x04034b50) throw new Error('GEEN_ZIP');
    let e = u8.length - 22;
    while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('GEEN_ZIP');
    const aantal = dv.getUint16(e + 10, true);
    let p = dv.getUint32(e + 16, true);
    const bestanden = {};
    for (let i = 0; i < aantal; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('KAPOTTE_ZIP');
      const methode = dv.getUint16(p + 10, true), grootte = dv.getUint32(p + 20, true);
      const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      const naam = new TextDecoder().decode(u8.subarray(p + 46, p + 46 + nl));
      bestanden[naam] = { methode, grootte, off };
      p += 46 + nl + xl + cl;
    }
    return {
      namen: Object.keys(bestanden),
      async tekst(naam) {
        const f = bestanden[naam];
        if (!f) return null;
        const lnl = dv.getUint16(f.off + 26, true), lxl = dv.getUint16(f.off + 28, true);
        const start = f.off + 30 + lnl + lxl;
        const data = u8.slice(start, start + f.grootte);
        if (f.methode === 0) return new TextDecoder().decode(data);
        if (f.methode !== 8) throw new Error('ONBEKENDE_ZIPMETHODE');
        const stroom = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
        return await new Response(stroom).text();
      },
    };
  }

  /* ---------- xml ---------- */

  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  function ontsnap(s) {
    return s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => {
      if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
      return ENT[e] ?? m;
    });
  }

  /* Boom van { naam, attr, kids[], tekst }. Naamruimte-voorvoegsels gaan eraf ("x:c" -> "c"). */
  function leesXml(xml) {
    const wortel = { naam: '#doc', attr: {}, kids: [], tekst: '' };
    const stapel = [wortel];
    const re = /<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!\[CDATA\[([\s\S]*?)\]\]>|([^<]+)/g;
    let m;
    while ((m = re.exec(xml))) {
      const top = stapel[stapel.length - 1];
      if (m[6] !== undefined) { top.tekst += ontsnap(m[6]); continue; }
      if (m[5] !== undefined) { top.tekst += m[5]; continue; }
      if (!m[2]) continue;
      const naam = m[2].replace(/^.*:/, '');
      if (m[1]) { if (stapel.length > 1) stapel.pop(); continue; }
      const attr = {};
      m[3].replace(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, (_, k, a, b) => { attr[k.replace(/^.*:/, '')] = ontsnap(a ?? b); });
      const el = { naam, attr, kids: [], tekst: '' };
      top.kids.push(el);
      if (!m[4]) stapel.push(el);
    }
    return wortel;
  }
  const kind = (el, naam) => el && el.kids.find(k => k.naam === naam);
  const kinderen = (el, naam) => (el ? el.kids.filter(k => k.naam === naam) : []);
  function alleTekst(el) { return el.naam === 't' ? el.tekst : el.kids.map(alleTekst).join(''); }

  /* ---------- kleuren ---------- */

  function hexNaarRgb(h) { return [0, 2, 4].map(i => parseInt(h.slice(i, i + 2), 16)); }
  function rgbNaarHex(r) { return r.map(x => Math.round(Math.max(0, Math.min(255, x))).toString(16).padStart(2, '0')).join('').toUpperCase(); }
  function rgbNaarHsl([r, g, b]) {
    r /= 255; g /= 255; b /= 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b), l = (max + min) / 2;
    if (max === min) return [0, 0, l];
    const d = max - min, s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    const h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    return [h / 6, s, l];
  }
  function hslNaarRgb([h, s, l]) {
    if (s === 0) return [l * 255, l * 255, l * 255];
    const f = (p, q, t) => { if (t < 0) t += 1; if (t > 1) t -= 1; if (t < 1 / 6) return p + (q - p) * 6 * t; if (t < 1 / 2) return q; if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6; return p; };
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
    return [f(p, q, h + 1 / 3) * 255, f(p, q, h) * 255, f(p, q, h - 1 / 3) * 255];
  }
  /* Tint zoals Excel: > 0 lichter, < 0 donkerder (op de lichtheid in HSL). */
  function metTint(hex, tint) {
    if (!tint) return hex;
    const [h, s, l] = rgbNaarHsl(hexNaarRgb(hex));
    const nl = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
    return rgbNaarHex(hslNaarRgb([h, s, nl]));
  }
  const INDEXED = { 8: '000000', 9: 'FFFFFF', 10: 'FF0000', 64: '000000', 65: 'FFFFFF' };

  function themaKleuren(themaXml) {
    if (!themaXml) return [];
    const boom = leesXml(themaXml);
    let schema = null;
    (function zoek(el) { if (schema) return; if (el.naam === 'clrScheme') { schema = el; return; } el.kids.forEach(zoek); })(boom);
    if (!schema) return [];
    const kleur = n => { const el = kind(schema, n); const k = el && el.kids[0]; return k ? (k.attr.lastClr || k.attr.val || '000000').toUpperCase() : '000000'; };
    // Excel-volgorde: 0 lt1, 1 dk1, 2 lt2, 3 dk2, 4-9 accent1-6, 10 hlink, 11 folHlink
    return ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'].map(kleur);
  }

  function maakKleur(thema) {
    return el => {
      if (!el) return null;
      let hex = null;
      if (el.attr.rgb) hex = el.attr.rgb.slice(-6).toUpperCase();
      else if (el.attr.theme !== undefined) hex = thema[+el.attr.theme] || null;
      else if (el.attr.indexed !== undefined) hex = INDEXED[+el.attr.indexed] || null;
      if (!hex) return null;
      return metTint(hex, parseFloat(el.attr.tint || 0));
    };
  }

  /* ---------- werkboek ---------- */

  function kolomNr(letters) { let n = 0; for (const c of letters) n = n * 26 + c.charCodeAt(0) - 64; return n; }
  function kolomLetters(n) { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = (n - 1 - r) / 26; } return s; }

  async function leesWerkboek(buffer) {
    const zip = await unzip(buffer);
    const wb = leesXml(await zip.tekst('xl/workbook.xml') || '');
    const rels = leesXml(await zip.tekst('xl/_rels/workbook.xml.rels') || '');
    const doelVan = {};
    (function loop(el) { if (el.naam === 'Relationship') doelVan[el.attr.Id] = el.attr.Target; el.kids.forEach(loop); })(rels);
    const bladen = [];
    (function loop(el) { if (el.naam === 'sheet') bladen.push({ naam: el.attr.name, doel: doelVan[el.attr.id] }); el.kids.forEach(loop); })(wb);

    const kleur = maakKleur(themaKleuren(await zip.tekst('xl/theme/theme1.xml')));
    const stijlen = leesXml(await zip.tekst('xl/styles.xml') || '');
    const ss = kind(stijlen, 'styleSheet');
    const fonts = kinderen(kind(ss, 'fonts'), 'font').map(f => ({ kleur: kleur(kind(f, 'color')), vet: !!kind(f, 'b'), schuin: !!kind(f, 'i') }));
    const fills = kinderen(kind(ss, 'fills'), 'fill').map(f => {
      const p = kind(f, 'patternFill');
      if (!p || p.attr.patternType === 'none' || !p.attr.patternType) return null;
      return kleur(kind(p, 'fgColor'));
    });
    const xfs = kinderen(kind(ss, 'cellXfs'), 'xf').map(x => ({ font: fonts[+x.attr.fontId || 0] || {}, vul: fills[+x.attr.fillId || 0] || null }));

    const sst = leesXml(await zip.tekst('xl/sharedStrings.xml') || '');
    const teksten = kinderen(kind(sst, 'sst'), 'si').map(leesSi);
    function leesSi(si) {
      const runs = kinderen(si, 'r');
      if (!runs.length) return [{ t: alleTekst(si), kleur: null, vet: null }];
      return runs.map(r => {
        const rp = kind(r, 'rPr');
        return { t: kind(r, 't') ? kind(r, 't').tekst : '', kleur: rp ? kleur(kind(rp, 'color')) : null, vet: rp ? !!kind(rp, 'b') : null };
      });
    }

    async function blad(naam) {
      const b = bladen.find(x => x.naam === naam);
      if (!b) return null;
      const pad = b.doel.startsWith('/') ? b.doel.slice(1) : 'xl/' + b.doel.replace(/^\.\//, '');
      const doc = leesXml(await zip.tekst(pad) || '');
      const ws = kind(doc, 'worksheet');
      const cellen = {};
      for (const rij of kinderen(kind(ws, 'sheetData'), 'row')) {
        for (const c of kinderen(rij, 'c')) {
          const ref = c.attr.r, m = /^([A-Z]+)(\d+)$/.exec(ref || '');
          if (!m) continue;
          const xf = xfs[+(c.attr.s || 0)] || { font: {}, vul: null };
          const v = kind(c, 'v'), is = kind(c, 'is');
          let runs = null, getal = null;
          if (c.attr.t === 's' && v) runs = teksten[+v.tekst] || null;
          else if (c.attr.t === 'inlineStr' && is) runs = leesSi(is);
          else if (c.attr.t === 'str' && v) runs = [{ t: v.tekst, kleur: null, vet: null }];
          else if (v && v.tekst !== '') { getal = Number(v.tekst); runs = [{ t: v.tekst, kleur: null, vet: null }]; }
          // Kleur per stuk tekst: eigen kleur van het stuk, anders de letterkleur van de cel
          const stukken = runs ? runs.map(r => ({ t: r.t, kleur: r.kleur || xf.font.kleur || null, vet: r.vet ?? !!xf.font.vet })) : [];
          cellen[ref] = {
            ref, kol: kolomNr(m[1]), rij: +m[2],
            tekst: stukken.map(s => s.t).join(''), stukken, getal,
            vul: xf.vul, letter: xf.font.kleur || null, vet: !!xf.font.vet, schuin: !!xf.font.schuin,
          };
        }
      }
      const samengevoegd = kinderen(kind(ws, 'mergeCells'), 'mergeCell').map(m => m.attr.ref);
      return { naam, cellen, samengevoegd };
    }

    return { bladen: bladen.map(b => b.naam), blad };
  }

  /* Excel-datumgetal (1900-systeem) naar 'jjjj-mm-dd'. */
  function serieNaarDatum(n) {
    const d = new Date(Math.round((n - 25569) * 86400000));
    return d.toISOString().slice(0, 10);
  }

  root.Xlsx = { unzip, leesXml, leesWerkboek, serieNaarDatum, metTint, kolomNr, kolomLetters };
})(typeof globalThis !== 'undefined' ? globalThis : this);
