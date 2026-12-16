/* Controle van de planning: notatie die afwijkt en datums die niet kloppen, met per regel een voorstel.
 *
 * Alleen het begin van een regel (dagen, datums, tijd) wordt herschreven; de titel blijft staan (dubbele spaties eruit).
 * Vorm zoals de rest van de planning: "wo 4-11 14:00 Titel", "di Titel", "ma 25-1 en di 26-1 Titel".
 *
 * - notatie: zelfde betekenis, andere schrijfwijze ("Wo-4-11", "31-08", "9.00- 13.00", "vrij", "Wo 30 september").
 *   Een voorstel telt alleen als de nieuwe regel precies hetzelfde wordt gelezen (datums, tijd, titel, soort).
 * - fout: dag en datum spreken elkaar tegen, of de datum valt niet in de week. Dan twee keuzes: de datum klopt (dag
 *   aanpassen) of de dag klopt (datum aanpassen). Kan geen van beide, dan alleen melden.
 */
(function (root) {
  'use strict';

  const P = () => root.Planning;
  const DAGEN = ['ma', 'di', 'wo', 'do', 'vr', 'za', 'zo'];
  const DAG = '(maandag|dinsdag|woensdag|donderdag|vrijdag|zaterdag|zondag|vrij|ma|di|wo|do|vr|za|zo)';
  const MAAND_RE = '(?:jan(?:uari)?|feb(?:ruari)?|m(?:aa)?rt|maart|apr(?:il)?|mei|jun(?:i)?|jul(?:i)?|aug(?:ustus)?|sep(?:t(?:ember)?)?|okt(?:ober)?|nov(?:ember)?|dec(?:ember)?)\\.?';
  const TUSSEN = '(?:\\s*(?:,|&|en|of|t/m|tm|tot|-)\\s*)';
  const TIJD = /^(\d{1,2}[:.]\d{2}(?:\s*(?:-|tot|–)\s*\d{1,2}(?:[:.]\d{2})?)?|\d{1,2}\s*-\s*\d{1,2}(?=\s|$))\s*(?:uur\b)?\s*/i;
  const dagIndex = w => DAGEN.indexOf(w.toLowerCase().slice(0, 2));
  const dm = d => `${+d.slice(8)}-${+d.slice(5, 7)}`;

  /* Het begin van een regel in stukjes. Elk stukje: { soort: 'datum'|'dag', dag, datum, fout, maandag } */
  function ontleed(regel, maandag) {
    let rest = regel.replace(/\s+/g, ' ').trim();
    const delen = [], verbindingen = [];
    for (let ronde = 0; ronde < 8; ronde++) {
      let m;
      if ((m = new RegExp('^(?:' + DAG + '\\b\\.?[\\s-]*)?(\\d{1,2})[-/](\\d{1,2})(?![\\d:.])(?:[-/](\\d{2,4}))?', 'i').exec(rest)) && +m[3] >= 1 && +m[3] <= 12 && +m[2] >= 1 && +m[2] <= 31) {
        const datum = P().leesRegel(`${+m[2]}-${+m[3]}`, maandag).datums[0] || null;
        if (!datum) return null;
        const dag = m[1] ? dagIndex(m[1]) : null;
        const fout = dag != null && dag !== P().dagVanWeek(datum) ? 'dag' : (datum < maandag || datum > P().plusDagen(maandag, 6) ? 'week' : null);
        delen.push({ soort: 'datum', dag, datum, jaar: m[4] || null, fout });
        rest = rest.slice(m[0].length);
      } else if ((m = new RegExp('^' + DAG + '\\b\\.?\\s+(\\d{1,2})(?:\\s+(' + MAAND_RE + '))?(?![\\d:.-])', 'i').exec(rest))) {
        const dag = dagIndex(m[1]), nr = +m[2];
        let datum = null;
        if (m[3]) datum = P().leesRegel(`${nr}-${maandNr(m[3])}`, maandag).datums[0] || null;
        else for (let i = 0; i < 7; i++) { const x = P().plusDagen(maandag, i); if (+x.slice(8) === nr) datum = x; }
        const inWeek = datum && datum >= maandag && datum <= P().plusDagen(maandag, 6);
        const fout = !datum ? 'week' : P().dagVanWeek(datum) !== dag ? 'dag' : !inWeek ? 'week' : null;
        delen.push({ soort: 'datum', dag, datum, fout });
        rest = rest.slice(m[0].length);
      } else if ((m = new RegExp('^' + DAG + '\\b\\.?(?=[\\s,&]|$)', 'i').exec(rest))) {
        delen.push({ soort: 'dag', dag: dagIndex(m[1]) });
        rest = rest.slice(m[0].length);
      } else break;

      const t = new RegExp('^' + TUSSEN).exec(rest);
      if (t && new RegExp('^' + TUSSEN + '(?:' + DAG + '\\b|\\d{1,2}[-/]\\d{1,2})', 'i').test(rest)) {
        verbindingen.push(t[0].trim().toLowerCase());
        rest = rest.slice(t[0].length);
      } else break;
    }
    let tijd = null;
    const zonder = rest.replace(/^[\s:,-]+/, '');
    const tm = TIJD.exec(zonder);
    if (tm && (delen.length || /^\s*\d{1,2}[:.]\d{2}/.test(rest))) {
      tijd = tm[1].replace(/\s+/g, '').replace(/\./g, ':').replace(/tot|–/g, '-');
      rest = zonder.slice(tm[0].length);
    }
    const titel = rest.replace(/^[\s:,–-]+/, '').replace(/\s+/g, ' ').trim();
    return { delen, verbindingen: verbindingen.slice(0, Math.max(0, delen.length - 1)), tijd, titel };
  }

  function maandNr(woord) {
    const w = woord.toLowerCase().replace('.', '');
    if (w.startsWith('maa') || w === 'mrt') return 3;
    const i = ['jan', 'feb', 'mrt', 'apr', 'mei', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec'].findIndex(m => w.startsWith(m));
    return i + 1;
  }

  const VERBINDING = { ',': ', ', '&': ' & ', en: ' en ', of: ' of ', 't/m': ' t/m ', tm: ' t/m ', tot: ' t/m ', '-': ' - ' };

  /* Regel opnieuw opbouwen. keuze: 'datum' (dag volgt de datum) of 'dag' (datum volgt de dag) bij een fout. */
  function bouw(o, maandag, keuze) {
    const kop = o.delen.map(d => {
      if (d.soort === 'dag') return DAGEN[d.dag];
      let datum = d.datum;
      if (d.fout && keuze === 'dag') {
        if (d.dag == null) return null; // geen dag om op terug te vallen
        datum = P().plusDagen(maandag, d.dag);
      } else if (d.fout === 'week' && keuze !== 'datum') return null;
      if (!datum) return null;
      return `${DAGEN[P().dagVanWeek(datum)]} ${dm(datum)}` + (d.jaar ? '-' + d.jaar : '');
    });
    if (kop.includes(null)) return null;
    let s = '';
    kop.forEach((k, i) => { s += (i ? VERBINDING[o.verbindingen[i - 1]] || ' ' : '') + k; });
    return [s, o.tijd, o.titel].filter(Boolean).join(' ');
  }

  const lezing = (tekst, maandag) => {
    const l = P().leesRegel(tekst, maandag);
    return JSON.stringify([l.soort, l.datums, l.tijd, l.titel]);
  };

  /* Voorstel voor één regel: null als er niets te doen is. */
  function voorstelVoor(regel, maandag) {
    const o = ontleed(regel, maandag);
    if (!o) return null;
    const fout = o.delen.find(d => d.fout);
    if (!fout) {
      const nieuw = bouw(o, maandag, null);
      if (!nieuw || nieuw.replace(/\s+/g, '') === regel.replace(/\s+/g, '')) return null; // alleen spaties: niet de moeite
      if (!o.delen.length && !o.tijd) return null; // regel zonder dag/datum/tijd: titel laten zoals hij is
      if (lezing(nieuw, maandag) !== lezing(regel, maandag)) return null; // zou de betekenis veranderen: niet voorstellen
      return { soort: 'notatie', nieuw };
    }
    const keuzes = [];
    for (const keuze of ['datum', 'dag']) {
      const nieuw = bouw(o, maandag, keuze);
      if (!nieuw || nieuw === regel || keuzes.some(k => k.nieuw === nieuw)) continue;
      const l = P().leesRegel(nieuw, maandag);
      if (l.let_op.length) continue; // klopt nog steeds niet (bv. datum in een andere week)
      keuzes.push({ keuze, nieuw, datums: l.datums });
    }
    const wat = fout.fout === 'dag'
      ? `${DAGEN[fout.dag]} past niet bij ${dm(fout.datum)} (dat is een ${DAGEN[P().dagVanWeek(fout.datum)]})`
      : 'datum valt niet in deze week';
    return { soort: 'fout', wat, keuzes };
  }

  /* Alle voorstellen voor de planning. Alleen de eerste regel van een item (daar staan dag, datum en tijd). */
  function zoek(planning, overslaan) {
    const weken = new Map(planning.weken.map(w => [w.id, w]));
    const uit = [];
    for (const it of planning.items) {
      if (overslaan && overslaan.has(it.id)) continue;
      const w = weken.get(it.week);
      if (!w || !it.bron || !it.bron.cel) continue;
      const regel = it.origineel.split('\n')[0];
      const v = voorstelVoor(regel, w.maandag);
      if (!v) continue;
      uit.push({ ...v, id: it.id, item: it, week: w, cel: it.bron.cel, nr: it.bron.regels[0], oud: regel });
    }
    for (const p of planning.problemen || []) uit.push({ soort: 'melding', wat: p.wat, cel: p.cel });
    return uit;
  }

  root.Controle = { zoek, voorstelVoor, ontleed };
})(typeof globalThis !== 'undefined' ? globalThis : this);
