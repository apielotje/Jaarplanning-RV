/* Checklist: het tweede blad van de planning (gemeten: "Checklist"). De opbouw van dat blad is niet vastgelegd, dus
 * algemeen gelezen: elke rij met tekst = een punt (cellen van links naar rechts), een rij met alleen één vette of
 * gekleurde cel = een kopje. Een getal dat een Excel-datum kan zijn wordt als datum getoond.
 *
 * Vinkjes in het blad (niet gemeten hoe ze er staan, dus alle gangbare vormen): een TRUE/FALSE-cel (selectievakje),
 * een cel met alleen een teken (✓ ✔ ☑ ✅ x v ja ok = af, ☐ ✗ ☒ nee = niet af; Wingdings ü þ, Wingdings 2 P R = af) of zo'n
 * teken voor of achter de tekst. Die cel/dat teken telt niet als tekst van het punt: `vink` (true/false, null = geen
 * vinkje in de rij) en `vinkCel`.
 *
 * Advies: komt een punt al ergens in de planning voor? Woorden van het punt (zonder kleine woordjes) vergeleken met
 * titel + regel van elk item; heel woord gelijk telt vol, alleen het begin (5 letters) half. Score = deel van de
 * woorden dat gevonden is, lange woorden tellen zwaarder. Vanaf 0.75 = staat er waarschijnlijk al in (groen).
 */
(function (root) {
  'use strict';

  const STOP = new Set(('de het een en of van voor met naar bij op in aan uit om te tot door over als dan dat die dit '
    + 'is zijn wordt worden word moet moeten kan kunnen wel niet nog ook al er hun ons onze je jij jullie we wij ze zij '
    + 'per via na tm t/m wie wat waar wanneer hoe klaar gedaan regelen maken doen sturen versturen plannen inplannen '
    + 'check checken controleren').split(' '));

  function woorden(tekst) {
    return String(tekst || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .split(/[^a-z0-9]+/).filter(w => w.length >= 3 && !STOP.has(w) && !/^\d+$/.test(w));
  }
  const stam = w => w.slice(0, 5);

  const AAN = /^(?:[✓✔☑✅]|x|v|ja|ok|true|waar)$/i, UIT = /^(?:[☐□✗✘☒❌]|nee|false|onwaar|-)$/i;
  const RAND = /^\s*([✓✔☑✅☐□✗✘☒❌])\s*|\s*([✓✔☑✅☐□✗✘☒❌])\s*$/u;
  /* Is deze cel een vinkje? true/false, of null als het gewone tekst is. */
  function vinkVan(c, t) {
    if (c.waar != null) return c.waar;
    if (c.lettertype && /wingdings/i.test(c.lettertype) && t.length <= 2) {
      return /2/.test(c.lettertype) ? /[PR]/.test(t) : /[üþ]/.test(t);
    }
    return AAN.test(t) ? true : UIT.test(t) ? false : null;
  }
  const isAan = ch => /[✓✔☑✅]/.test(ch);

  /* blad = { naam, cellen } uit Xlsx.leesWerkboek. Geeft [{ rij, tekst, delen[], hoofd, kop, cel, vink, vinkCel }]. */
  function lees(blad) {
    if (!blad) return [];
    const rijen = new Map();
    for (const c of Object.values(blad.cellen)) {
      const t = (c.getal != null && c.getal > 40000 && c.getal < 60000 && Number.isInteger(c.getal))
        ? root.Xlsx.serieNaarDatum(c.getal).split('-').reverse().map(Number).join('-')
        : String(c.tekst || '').replace(/\s+/g, ' ').trim();
      if (!t) continue;
      if (!rijen.has(c.rij)) rijen.set(c.rij, []);
      rijen.get(c.rij).push({ ...c, t });
    }
    const uit = [];
    for (let [rij, cs] of [...rijen].sort((a, b) => a[0] - b[0])) {
      cs.sort((a, b) => a.kol - b.kol);
      // vinkjes eruit: hele cel, of een teken voor/achter de tekst (de eerste telt)
      let vink = null, vinkCel = null;
      const tekst = [];
      for (const c of cs) {
        const v = vinkVan(c, c.t);
        if (v != null) { if (vink == null) { vink = v; vinkCel = c.ref; } continue; }
        const m = RAND.exec(c.t);
        if (m) {
          if (vink == null) { vink = isAan(m[1] || m[2]); vinkCel = c.ref; }
          const rest = c.t.replace(RAND, '').trim();
          if (rest) tekst.push({ ...c, t: rest });
          continue;
        }
        tekst.push(c);
      }
      if (!tekst.length) continue; // rij met alleen een vinkje
      cs = tekst;
      const delen = cs.map(c => c.t);
      const kop = cs.length === 1 && (cs[0].vet || !!cs[0].vul);
      const hoofd = delen.reduce((a, b) => (b.length > a.length ? b : a), ''); // de omschrijving: langste cel
      uit.push({ rij, cel: cs[0].ref, tekst: delen.join(' · '), delen, hoofd, kop: kop && vink == null, vink, vinkCel });
    }
    return uit;
  }

  /* Beste treffers in de planning voor één punt: [{ item, score }] (score 0-1), hoogste eerst. */
  function advies(punt, items, max = 3) {
    const ws = [...new Set(woorden(punt.hoofd || punt.tekst))];
    if (!ws.length) return [];
    const gewicht = w => Math.min(w.length, 8);
    const totaal = ws.reduce((s, w) => s + gewicht(w), 0);
    const uit = [];
    for (const it of items) {
      const iw = woorden((it.titel || '') + ' ' + it.origineel), heel = new Set(iw), stammen = new Set(iw.map(stam));
      // heel woord gelijk = vol, alleen het begin (5 letters) gelijk = half
      const score = ws.reduce((s, w) => s + (heel.has(w) ? gewicht(w) : stammen.has(stam(w)) ? gewicht(w) / 2 : 0), 0) / totaal;
      if (score >= 0.34) uit.push({ item: it, score });
    }
    return uit.sort((a, b) => b.score - a.score).slice(0, max);
  }

  root.Checklist = { lees, advies, woorden };
})(typeof globalThis !== 'undefined' ? globalThis : this);
