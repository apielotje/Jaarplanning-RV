/* Van de cellen van het jaarplanning-blad naar weken en activiteiten.
 *
 * Opbouw van het blad (zie CLAUDE.md): blokken per periode. In elk blok een rij "week NN" met per kolom een week,
 * daaronder de maandag (Excel-datum), de lesweek, het thema van de week, een cel met activiteiten en een cel met de
 * vaste overleggen. Een activiteit is één regel in zo'n cel ("di 22-9 13:00 Studentpanel 1"). Rood = nieuw.
 *
 * Elke activiteit onthoudt waar hij vandaan komt (cel + regelnummer), zodat bewerken later precies die regel raakt.
 */
(function (root) {
  'use strict';

  const DAGEN = ['ma', 'di', 'wo', 'do', 'vr', 'za', 'zo'];
  const MAANDEN = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'];
  const MAAND_RE = '(jan(?:uari)?|feb(?:ruari)?|m(?:aa)?rt|maart|apr(?:il)?|mei|jun(?:i)?|jul(?:i)?|aug(?:ustus)?|sep(?:t(?:ember)?)?|okt(?:ober)?|nov(?:ember)?|dec(?:ember)?)\\.?';

  /* ---------- datums (als 'jjjj-mm-dd', in UTC gerekend) ---------- */

  const naarDatum = s => new Date(s + 'T00:00:00Z');
  const naarTekst = d => d.toISOString().slice(0, 10);
  const plusDagen = (s, n) => { const d = naarDatum(s); d.setUTCDate(d.getUTCDate() + n); return naarTekst(d); };
  const dagVanWeek = s => (naarDatum(s).getUTCDay() + 6) % 7; // 0 = maandag

  /* Datum d-m bij een week: het jaar waarbij de datum het dichtst bij de maandag ligt. */
  function datumBijWeek(dag, maand, maandag) {
    const jaar = +maandag.slice(0, 4);
    let beste = null, afstand = Infinity;
    for (const j of [jaar - 1, jaar, jaar + 1]) {
      const d = new Date(Date.UTC(j, maand - 1, dag));
      if (d.getUTCMonth() !== maand - 1) continue; // 31-2 e.d.
      const a = Math.abs(d - naarDatum(maandag));
      if (a < afstand) { afstand = a; beste = naarTekst(d); }
    }
    return beste;
  }

  function maandNr(woord) {
    const w = woord.toLowerCase().replace('.', '');
    if (w.startsWith('maa') || w === 'mrt') return 3;
    const i = MAANDEN.findIndex(m => w.startsWith(m));
    return i < 0 ? null : i + 1;
  }

  /* ---------- één regel uitlezen ---------- */

  const DAG = '(maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag|zondag|vrij|ma|di|wo|do|vr|za|zo)';
  const dagIndex = w => DAGEN.indexOf(w.toLowerCase().slice(0, 2));
  const TUSSEN = '(?:\\s*(?:,|&|en|of|t/m|tm|tot|-)\\s*)';
  const TIJD = /^(\d{1,2}[:.]\d{2}(?:\s*(?:-|tot|–)\s*\d{1,2}(?:[:.]\d{2})?)?|\d{1,2}\s*-\s*\d{1,2}(?=\s|$))\s*(?:uur\b)?\s*/i;

  /* Leest het begin van een regel: dagen, datums en een tijd. Geeft { datums[], dagen[], tijd, titel, soort }.
   * soort: 'datum' (met d-m), 'dag' (alleen dagnaam, evt. met dagnummer), 'tijd' (begint met een tijd), 'tekst'. */
  function leesRegel(regel, maandag) {
    let rest = regel.replace(/\s+/g, ' ').trim();
    const datums = [], dagen = [], let_op = [];
    let gezien = false, verbinding = null, soort = 'tekst';

    for (let ronde = 0; ronde < 8; ronde++) {
      let m;
      // "di 22-9", "Wo-4-11", "22-9", "di 22/9"
      if ((m = new RegExp('^(?:' + DAG + '\\b\\.?[\\s-]*)?(\\d{1,2})[-/](\\d{1,2})(?![\\d:.])(?:[-/](\\d{2,4}))?', 'i').exec(rest)) && +m[3] >= 1 && +m[3] <= 12 && +m[2] >= 1 && +m[2] <= 31) {
        if (!maandag) break;
        const d = datumBijWeek(+m[2], +m[3], maandag);
        if (d) {
          if (verbinding === 'tm' && datums.length) { // reeks
            for (let x = plusDagen(datums[datums.length - 1], 1); x <= d && datums.length < 60; x = plusDagen(x, 1)) datums.push(x);
          } else datums.push(d);
          if (m[1] && dagIndex(m[1]) !== dagVanWeek(d)) let_op.push('dag past niet bij de datum');
        }
        soort = 'datum'; gezien = true;
        rest = rest.slice(m[0].length);
      // "Wo 30 september", "wo 25 nov.", "Wo 25", "do 21"
      } else if ((m = new RegExp('^' + DAG + '\\b\\.?\\s+(\\d{1,2})(?:\\s+' + MAAND_RE + ')?(?![\\d:.-])', 'i').exec(rest))) {
        const dag = dagIndex(m[1]), nr = +m[2];
        let d = null;
        if (maandag) {
          if (m[3]) d = datumBijWeek(nr, maandNr(m[3]), maandag);
          else for (let i = 0; i < 7; i++) { const x = plusDagen(maandag, i); if (+x.slice(8) === nr) d = x; }
          if (!d || dagVanWeek(d) !== dag) {
            // dagnummer valt niet in deze week: ga uit van de dagnaam
            if (d) let_op.push('dag past niet bij de datum');
            else let_op.push('datum valt niet in deze week');
            d = plusDagen(maandag, dag);
          }
          datums.push(d);
        }
        soort = 'datum'; gezien = true;
        rest = rest.slice(m[0].length);
      // "di", "di,wo,do"
      } else if ((m = new RegExp('^' + DAG + '\\b\\.?(?=[\\s,&]|$)', 'i').exec(rest))) {
        dagen.push(dagIndex(m[1]));
        if (soort === 'tekst') soort = 'dag';
        gezien = true;
        rest = rest.slice(m[0].length);
      } else break;

      const t = new RegExp('^' + TUSSEN).exec(rest);
      if (t && new RegExp('^' + TUSSEN + '(?:' + DAG + '\\b|\\d{1,2}[-/]\\d{1,2})', 'i').test(rest)) {
        verbinding = /t\/?m|tot/i.test(t[0]) ? 'tm' : 'los';
        rest = rest.slice(t[0].length);
      } else break;
    }

    // Dagnamen zonder datum: omzetten naar datums in deze week
    if (!datums.length && dagen.length && maandag) for (const d of dagen) datums.push(plusDagen(maandag, d));

    let tijd = null;
    const tm = TIJD.exec(rest.replace(/^[\s:,-]+/, ''));
    if (tm && (gezien || /^\s*\d{1,2}[:.]\d{2}/.test(rest))) {
      tijd = tm[1].replace(/\s+/g, '').replace(/\./g, ':').replace(/tot|–/g, '-');
      rest = rest.replace(/^[\s:,-]+/, '').slice(tm[0].length);
      if (!gezien) soort = 'tijd';
    }
    const titel = rest.replace(/^[\s:,–-]+/, '').trim();
    if (maandag && datums.some(d => d < maandag || d > plusDagen(maandag, 6)) && !let_op.length) let_op.push('datum valt niet in deze week');
    return { soort, datums: [...new Set(datums)].sort(), tijd, titel, let_op };
  }

  /* Cel in regels knippen; per regel ook of hij (overwegend) rood is. */
  function regelsVan(cel) {
    if (!cel || !cel.stukken.length) return [];
    const regels = [{ tekst: '', rood: 0, totaal: 0 }];
    for (const s of cel.stukken) {
      const delen = s.t.split(/\r?\n/);
      delen.forEach((deel, i) => {
        if (i > 0) regels.push({ tekst: '', rood: 0, totaal: 0 });
        const r = regels[regels.length - 1];
        r.tekst += deel;
        const n = deel.replace(/\s/g, '').length;
        r.totaal += n;
        if (isRood(s.kleur)) r.rood += n;
      });
    }
    return regels.map((r, i) => ({ nr: i, tekst: r.tekst, rood: r.totaal > 0 && r.rood * 2 > r.totaal }));
  }

  function isRood(hex) {
    if (!hex) return false;
    const [r, g, b] = [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16));
    return r > 170 && g < 110 && b < 110;
  }

  /* Alle regels van één cel (activiteiten of overleg) naar items. */
  function itemsUitCel(cel, week, soortCel) {
    const items = [];
    let vorige = null, vorigeLeeg = true, vorigeRood = false;
    for (const r of regelsVan(cel)) {
      if (!r.tekst.trim()) { vorigeLeeg = true; vorige = null; continue; }
      const roodBoven = vorigeRood; vorigeRood = r.rood;
      const l = leesRegel(r.tekst, week.maandag);
      const bron = { cel: cel.ref, regels: [r.nr] };
      if (l.soort === 'tekst' && vorige && !vorigeLeeg && (r.rood === roodBoven || !vorige.titel)) {
        // vervolg van de regel erboven (lange titel over twee regels, of tijd en titel apart);
        // wisselt de kleur (zwart -> rood), dan is het een nieuw item
        vorige.titel = (vorige.titel ? vorige.titel + ' ' : '') + l.titel;
        vorige.origineel += '\n' + r.tekst;
        vorige.bron.regels.push(r.nr);
        vorige.nieuw = vorige.nieuw || r.rood;
        vorigeLeeg = false;
        continue;
      }
      let datums = l.datums;
      if (l.soort === 'tijd' && vorige && vorige.datums.length) datums = vorige.datums.slice(); // "13:00 Teamplan" onder een dag
      const item = {
        id: week.id + ':' + cel.ref + ':' + r.nr,
        soort: soortCel,
        datums,
        heleWeek: !datums.length,
        tijd: l.tijd,
        titel: l.titel, // leeg als de regel alleen een datum/tijd is; de titel volgt dan vaak op de regel eronder
        origineel: r.tekst,
        nieuw: r.rood,
        let_op: l.let_op,
        week: week.id,
        bron,
      };
      items.push(item);
      vorige = item; vorigeLeeg = false;
    }
    return items;
  }

  /* ---------- het hele blad ---------- */

  const WEEK_RE = /^\s*week\s*(\d{1,2})\s*$/i;

  /* Vindt de blokken: rijen waarin minstens drie cellen "week NN" bevatten. */
  function vindBlokken(cellen) {
    const perRij = {};
    for (const c of Object.values(cellen)) if (WEEK_RE.test(c.tekst)) (perRij[c.rij] = perRij[c.rij] || []).push(c);
    return Object.entries(perRij).filter(([, cs]) => cs.length >= 3).map(([rij, cs]) => ({ rij: +rij, kolommen: cs.map(c => c.kol).sort((a, b) => a - b) })).sort((a, b) => a.rij - b.rij);
  }

  function maandagUit(cel) {
    if (!cel) return null;
    if (cel.getal != null && cel.getal > 30000 && cel.getal < 80000) return root.Xlsx.serieNaarDatum(cel.getal);
    const m = /(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})/.exec(cel.tekst);
    return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : null;
  }

  /* Blad -> { weken[], items[], periodes[], problemen[] } */
  function leesPlanning(blad) {
    const { cellen } = blad;
    const L = n => root.Xlsx.kolomLetters(n);
    const cel = (k, r) => cellen[L(k) + r] || null;
    const weken = [], items = [], periodes = [], problemen = [];

    for (const [bi, blok] of vindBlokken(cellen).entries()) {
      // Periodenaam: tekst in kolom A van het blok (samengevoegde cel)
      let periode = null;
      for (let r = blok.rij; r <= blok.rij + 5 && !periode; r++) {
        const a = cel(1, r);
        if (a && /periode/i.test(a.tekst)) periode = a.tekst.trim();
      }
      periode = periode || `Periode ${bi + 1}`;
      const pWeken = [];
      for (const k of blok.kolommen) {
        const kop = cel(k, blok.rij);
        const maandag = maandagUit(cel(k, blok.rij + 1));
        const nr = +WEEK_RE.exec(kop.tekst)[1];
        if (!maandag) { problemen.push({ cel: L(k) + (blok.rij + 1), wat: 'geen maandag-datum' }); continue; }
        if (dagVanWeek(maandag) !== 0) problemen.push({ cel: L(k) + (blok.rij + 1), wat: 'datum is geen maandag' });
        const thema = cel(k, blok.rij + 3);
        const week = {
          id: maandag,
          nr,
          maandag,
          periode,
          lesweek: (cel(k, blok.rij + 2)?.tekst || '').trim(),
          thema: thema ? thema.tekst.trim() : '',
          themaNieuw: thema ? regelsVan(thema).some(r => r.rood) : false,
          themaStukken: thema ? thema.stukken.filter(s => s.t).map(s => ({ t: s.t, nieuw: isRood(s.kleur) })) : [],
          kleur: (thema && thema.vul) || kop.vul || null,
          kopKleur: kop.vul || null,
          cellen: { kop: kop.ref, lesweek: L(k) + (blok.rij + 2), activiteiten: L(k) + (blok.rij + 4), overleg: L(k) + (blok.rij + 5), thema: L(k) + (blok.rij + 3) },
        };
        weken.push(week);
        pWeken.push(week.id);
        for (const [rij, soort] of [[blok.rij + 4, 'activiteit'], [blok.rij + 5, 'overleg']]) {
          const c = cel(k, rij);
          if (c) items.push(...itemsUitCel(c, week, soort));
        }
      }
      periodes.push({ naam: periode, weken: pWeken });
    }
    weken.sort((a, b) => a.maandag.localeCompare(b.maandag));
    return { weken, items, periodes, problemen };
  }

  /* Kiest het blad met de meeste weekrijen. */
  async function leesBestand(buffer) {
    const wb = await root.Xlsx.leesWerkboek(buffer);
    let beste = null;
    for (const naam of wb.bladen) {
      const b = await wb.blad(naam);
      const n = vindBlokken(b.cellen).reduce((s, x) => s + x.kolommen.length, 0);
      if (n && (!beste || n > beste.n)) beste = { n, blad: b };
    }
    if (!beste) throw new Error('GEEN_PLANNING');
    // Checklist: het blad dat zo heet, anders geen (lib/checklist.js)
    const cNaam = wb.bladen.find(n => n !== beste.blad.naam && /checklist/i.test(n));
    const checklist = cNaam && root.Checklist ? { blad: cNaam, punten: root.Checklist.lees(await wb.blad(cNaam)) } : null;
    return { blad: beste.blad.naam, ...leesPlanning(beste.blad), checklist };
  }

  root.Planning = { leesRegel, regelsVan, itemsUitCel, leesPlanning, leesBestand, vindBlokken, plusDagen, dagVanWeek, isRood };
})(typeof globalThis !== 'undefined' ? globalThis : this);
