/* Bewerken van de jaarplanning: gericht één cel aanpassen in de xlsx, zonder de rest van het bestand aan te raken.
 *
 * Een cel is een lijst regels; een regel is een lijst stukken { t, rpr } (rpr = de ruwe <rPr>-XML van dat stuk, met
 * kleur, letter en grootte). Zo blijven rood en zwart per regel precies staan. Een gewijzigde cel krijgt een nieuwe
 * gedeelde tekst (sharedStrings) en de cel wijst daarnaar; de oude tekst ruimt Excel zelf op.
 *
 * Elke bewerking wordt gecontroleerd door de cel opnieuw te lezen met Planning: alle andere items in de cel moeten
 * precies hetzelfde blijven en het nieuwe item moet er staan zoals bedoeld. Zo niet, dan wordt er niets opgeslagen.
 */
(function (root) {
  'use strict';

  const ROOD = 'FFFF0000', ZWART = 'FF000000';
  const DAGEN = ['ma', 'di', 'wo', 'do', 'vr', 'za', 'zo'];

  class BewerkFout extends Error {
    constructor(code, tekst) { super(tekst); this.code = code; }
  }

  const xmlEsc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const attr = (xml, naam) => { const m = new RegExp('\\s' + naam + '="([^"]*)"').exec(xml); return m ? m[1] : null; };

  /* ---------- het werkboek openen ---------- */

  async function open(buffer, bladNaam) {
    const X = root.Xlsx;
    const zip = await X.unzip(buffer);
    const wb = await zip.tekst('xl/workbook.xml');
    const rels = await zip.tekst('xl/_rels/workbook.xml.rels');
    let rid = null;
    for (const m of wb.matchAll(/<sheet\b[^>]*>/g)) if (X.ontsnap(attr(m[0], 'name') || '') === bladNaam) rid = attr(m[0], 'r:id');
    if (!rid) throw new BewerkFout('BLAD', 'Blad niet gevonden: ' + bladNaam);
    let doel = null;
    for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) if (attr(m[0], 'Id') === rid) doel = attr(m[0], 'Target');
    const bladPad = doel.startsWith('/') ? doel.slice(1) : 'xl/' + doel.replace(/^\.\//, '');
    let blad = await zip.tekst(bladPad);
    let sst = await zip.tekst('xl/sharedStrings.xml');
    if (sst == null) throw new BewerkFout('BESTAND', 'Het bestand heeft geen gedeelde teksten (sharedStrings).');
    const stijl = await zip.tekst('xl/styles.xml') || '';

    // Gedeelde teksten als ruwe XML per <si>
    const siLijst = [...sst.matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map(m => m[1] || '');
    const fonts = (((/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(stijl)) || [])[1] || '').match(/<font\b[^>]*?(?:\/>|>[\s\S]*?<\/font>)/g) || [];
    const xfs = (((/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stijl)) || [])[1] || '').match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || [];
    let gewijzigd = false;

    const celRe = ref => new RegExp('<c r="' + ref + '"(?=[\\s/>])[^>]*?(?:\\/>|>[\\s\\S]*?<\\/c>)');

    function celXml(ref) { const m = celRe(ref).exec(blad); return m ? m[0] : null; }

    /* <rPr> voor nieuwe tekst in deze cel: de letter van de cel (zonder kleur). */
    function basisRpr(ref) {
      const c = celXml(ref);
      const xf = xfs[+(c && attr(c, 's') || 0)] || '';
      const font = fonts[+(attr(xf, 'fontId') || 0)] || '';
      const binnen = (/<font\b[^>]*>([\s\S]*?)<\/font>/.exec(font) || [])[1] || '';
      return '<rPr>' + binnen.replace(/<color\b[^>]*\/>|<color\b[^>]*>[\s\S]*?<\/color>/g, '').replace(/<name\b/g, '<rFont') + '</rPr>';
    }
    function letterKleur(ref) {
      const c = celXml(ref);
      const xf = xfs[+(c && attr(c, 's') || 0)] || '';
      const font = fonts[+(attr(xf, 'fontId') || 0)] || '';
      const k = /<color\b[^>]*\srgb="([0-9A-Fa-f]{8})"/.exec(font);
      return k ? k[1].slice(2).toUpperCase() : null;
    }

    /* Regels van een cel. */
    function regels(ref) {
      const c = celXml(ref);
      if (!c) return [];
      const t = attr(c, 't');
      let stukken = [];
      if (t === 's') {
        const v = /<v>(\d+)<\/v>/.exec(c);
        stukken = v ? leesSi(siLijst[+v[1]] || '') : [];
      } else if (t === 'inlineStr') {
        stukken = leesSi((/<is>([\s\S]*?)<\/is>/.exec(c) || [])[1] || '');
      } else if (t === 'str' || !t) {
        const v = /<v>([\s\S]*?)<\/v>/.exec(c);
        if (v) {
          if (!t) throw new BewerkFout('GEEN_TEKST', `Cel ${ref} bevat een getal of formule; die past de kalender niet aan.`);
          stukken = [{ t: X.ontsnap(v[1]), rpr: '' }];
        }
      } else throw new BewerkFout('GEEN_TEKST', `Cel ${ref} bevat geen tekst; die past de kalender niet aan.`);
      if (/<f[\s>]/.test(c)) throw new BewerkFout('GEEN_TEKST', `Cel ${ref} bevat een formule; die past de kalender niet aan.`);
      return naarRegels(stukken);
    }

    function leesSi(si) {
      if (!/<r>/.test(si)) {
        const t = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/.exec(si);
        return [{ t: t ? X.ontsnap(t[1]) : '', rpr: '' }];
      }
      return [...si.matchAll(/<r>([\s\S]*?)<\/r>/g)].map(m => {
        const rpr = (/<rPr>[\s\S]*?<\/rPr>|<rPr\/>/.exec(m[1]) || [''])[0];
        const t = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/.exec(m[1]);
        return { t: t ? X.ontsnap(t[1]) : '', rpr };
      });
    }

    /* Nieuwe regels in een cel zetten. */
    function zetRegels(ref, nieuweRegels) {
      const stukken = naarStukken(nieuweRegels);
      const oud = celXml(ref);
      const s = oud ? attr(oud, 's') : null;
      const sAttr = s != null ? ` s="${s}"` : '';
      let nieuweCel;
      if (!stukken.length) nieuweCel = `<c r="${ref}"${sAttr}/>`;
      else {
        const si = stukken.map(x => `<r>${x.rpr || ''}<t xml:space="preserve">${xmlEsc(x.t)}</t></r>`).join('');
        siLijst.push(si);
        const nr = siLijst.length - 1;
        sst = sst.replace(/<\/sst>\s*$/, `<si>${si}</si></sst>`);
        sst = sst.replace(/(<sst\b[^>]*\suniqueCount=")(\d+)"/, (_, a, n) => a + (+n + 1) + '"');
        if (!(oud && attr(oud, 't') === 's')) sst = sst.replace(/(<sst\b[^>]*\scount=")(\d+)"/, (_, a, n) => a + (+n + 1) + '"');
        nieuweCel = `<c r="${ref}"${sAttr} t="s"><v>${nr}</v></c>`;
      }
      if (oud) blad = blad.replace(celRe(ref), nieuweCel);
      else blad = voegCelIn(blad, ref, nieuweCel);
      gewijzigd = true;
    }

    return {
      bladPad, regels, zetRegels, basisRpr, letterKleur,
      get gewijzigd() { return gewijzigd; },
      async bouw() {
        zip.vervang(bladPad, blad);
        zip.vervang('xl/sharedStrings.xml', sst);
        return zip.bouw();
      },
    };
  }

  function voegCelIn(blad, ref, celXml) {
    const [, kol, rij] = /^([A-Z]+)(\d+)$/.exec(ref);
    const kolNr = root.Xlsx.kolomNr(kol);
    const rijRe = new RegExp('<row r="' + rij + '"(?=[\\s/>])[^>]*?(\\/>|>[\\s\\S]*?<\\/row>)');
    const m = rijRe.exec(blad);
    if (m) {
      let rijXml = m[0];
      if (m[1] === '/>') rijXml = rijXml.replace(/\/>$/, '></row>');
      let plek = rijXml.lastIndexOf('</row>');
      for (const c of rijXml.matchAll(/<c r="([A-Z]+)\d+"/g)) {
        if (root.Xlsx.kolomNr(c[1]) > kolNr) { plek = c.index; break; }
      }
      rijXml = rijXml.slice(0, plek) + celXml + rijXml.slice(plek);
      return blad.replace(rijRe, rijXml);
    }
    const nieuweRij = `<row r="${rij}">${celXml}</row>`;
    for (const r of blad.matchAll(/<row r="(\d+)"/g)) if (+r[1] > +rij) return blad.slice(0, r.index) + nieuweRij + blad.slice(r.index);
    if (/<sheetData\/>/.test(blad)) return blad.replace('<sheetData/>', `<sheetData>${nieuweRij}</sheetData>`);
    return blad.replace('</sheetData>', nieuweRij + '</sheetData>');
  }

  /* ---------- regels en stukken ---------- */

  function naarRegels(stukken) {
    const regels = [[]];
    for (const s of stukken) {
      s.t.split('\n').forEach((deel, i) => {
        if (i > 0) regels.push([]);
        const d = deel.replace(/\r$/, '');
        if (d) regels[regels.length - 1].push({ t: d, rpr: s.rpr });
      });
    }
    if (regels.length === 1 && !regels[0].length) return [];
    return regels;
  }

  /* Regels terug naar stukken. Het enter-teken hoort bij het eind van de vorige regel (zoals Excel het opslaat). */
  function naarStukken(regels) {
    const uit = [];
    regels.forEach((regel, i) => {
      if (i > 0) {
        if (uit.length) uit[uit.length - 1].t += '\n';
        else uit.push({ t: '\n', rpr: (regel[0] || {}).rpr || '' });
      }
      for (const s of regel) {
        if (!s.t) continue;
        const vorige = uit[uit.length - 1];
        if (vorige && vorige.rpr === s.rpr) vorige.t += s.t;
        else uit.push({ t: s.t, rpr: s.rpr });
      }
    });
    if (!uit.some(s => s.t.replace(/\n/g, ''))) return [];
    return uit;
  }

  const tekstVan = regel => regel.map(s => s.t).join('');
  const isRoodRpr = rpr => /<color\b[^>]*\srgb="(?:FF)?FF0000"/i.test(rpr || '');

  function metKleur(rpr, rood, basis) {
    const kleur = `<color rgb="${rood ? ROOD : ZWART}"/>`;
    const r = rpr || basis || '<rPr></rPr>';
    if (/<color\b/.test(r)) return r.replace(/<color\b[^>]*\/>|<color\b[^>]*>[\s\S]*?<\/color>/, kleur);
    if (/<sz\b[^>]*\/>/.test(r)) return r.replace(/(<sz\b[^>]*\/>)/, '$1' + kleur);
    return r.replace(/<rPr>/, '<rPr>' + kleur).replace(/<rPr\/>/, '<rPr>' + kleur + '</rPr>');
  }

  /* Een nieuwe regel van één kleur. */
  function maakRegel(tekst, rood, basis) { return [{ t: tekst, rpr: metKleur('', rood, basis) }]; }

  /* ---------- van formulier naar regeltekst ---------- */

  const dm = d => `${+d.slice(8)}-${+d.slice(5, 7)}`;
  const dagnaam = d => DAGEN[root.Planning.dagVanWeek(d)];

  /* { titel, datum, tot, tijd, soort, heleWeek } -> regel zoals collega's hem schrijven ("wo 4-11 14:00 Teamuitje"). */
  function regelTekst(v) {
    const titel = String(v.titel || '').replace(/\s+/g, ' ').trim();
    if (!titel) throw new BewerkFout('INVOER', 'Vul een titel in.');
    const tijd = String(v.tijd || '').replace(/\s+/g, '').replace(/\./g, ':');
    if (tijd && !/^\d{1,2}:\d{2}(-\d{1,2}(:\d{2})?)?$/.test(tijd)) throw new BewerkFout('INVOER', 'Schrijf de tijd als 13:00 of 13:00-15:00.');
    if (v.heleWeek) return (tijd ? tijd + ' ' : '') + titel;
    if (!v.datum) throw new BewerkFout('INVOER', 'Kies een datum.');
    let kop;
    if (v.tot && v.tot > v.datum) kop = `${dagnaam(v.datum)} ${dm(v.datum)} t/m ${dagnaam(v.tot)} ${dm(v.tot)}`;
    else if (v.soort === 'overleg') kop = dagnaam(v.datum);
    else kop = `${dagnaam(v.datum)} ${dm(v.datum)}`;
    return kop + (tijd ? ' ' + tijd : '') + ' ' + titel;
  }

  /* ---------- controleren door opnieuw te lezen ---------- */

  function itemsVan(doc, ref, regels, week, soort) {
    const lk = doc.letterKleur(ref);
    const stukken = [];
    regels.forEach((regel, i) => {
      if (i > 0) stukken.push({ t: '\n', kleur: null });
      for (const s of regel) {
        const k = /<color\b[^>]*\srgb="([0-9A-Fa-f]{8})"/.exec(s.rpr || '');
        stukken.push({ t: s.t, kleur: k ? k[1].slice(2).toUpperCase() : (/<color\b/.test(s.rpr || '') ? null : lk) });
      }
    });
    return root.Planning.itemsUitCel({ ref, stukken }, week, soort);
  }
  const sig = it => JSON.stringify([it.datums, it.tijd, it.titel, it.heleWeek, it.nieuw, it.soort]);
  function zelfde(a, b) { const x = a.map(sig).sort(), y = b.map(sig).sort(); return JSON.stringify(x) === JSON.stringify(y); }

  /* Waar staat het item nu in de cel? Eerst op de oude regelnummers, anders op de tekst (als die één keer voorkomt). */
  function vindRegels(regels, item) {
    const doel = item.origineel.split('\n').map(s => s.replace(/\r$/, ''));
    const past = start => doel.every((t, i) => regels[start + i] && tekstVan(regels[start + i]) === t);
    const eerste = item.bron.regels[0];
    if (past(eerste) && item.bron.regels.every((r, i) => r === eerste + i)) return item.bron.regels.slice();
    const treffers = [];
    for (let i = 0; i < regels.length; i++) if (past(i)) treffers.push(i);
    if (treffers.length === 1) return doel.map((_, i) => treffers[0] + i);
    throw new BewerkFout('VERANDERD', 'Dit item is intussen in Excel veranderd. Ververs de kalender en probeer het opnieuw.');
  }

  function zoekWeek(planning, datum) {
    const ma = root.Planning.plusDagen(datum, -root.Planning.dagVanWeek(datum));
    const w = planning.weken.find(x => x.maandag === ma);
    if (!w) throw new BewerkFout('GEEN_WEEK', 'Die datum valt niet in een week van de planning.');
    return w;
  }

  /* Haalt regels weg; ruimt een lege regel op als die daardoor overbodig wordt. Geeft varianten (met en zonder opruimen). */
  function zonderRegels(regels, nrs) {
    const kaal = regels.filter((_, i) => !nrs.includes(i));
    const leeg = r => !tekstVan(r).trim();
    const netjes = kaal.filter((r, i) => !(leeg(r) && (i === 0 || i === kaal.length - 1 || leeg(kaal[i - 1]))));
    return JSON.stringify(netjes) === JSON.stringify(kaal) ? [kaal] : [netjes, kaal];
  }

  /* Plekken om een nieuwe regel in te voegen, beste eerst. */
  function plekken(doc, ref, regels, week, soort, datum) {
    const items = itemsVan(doc, ref, regels, week, soort);
    const leeg = () => [];
    let na = -1; // index van de laatste regel van het laatste item dat eerder of op dezelfde dag is
    if (datum) {
      for (const it of items) if (it.heleWeek || (it.datums[0] && it.datums[0] <= datum)) na = Math.max(na, ...it.bron.regels);
    } else {
      for (const it of items) if (it.heleWeek) na = Math.max(na, ...it.bron.regels);
    }
    const voeg = (lijst, i, ...nieuw) => [...lijst.slice(0, i), ...nieuw, ...lijst.slice(i)];
    return [
      r => voeg(regels, na + 1, r),
      r => voeg(regels, na + 1, r, leeg()),
      r => (na >= 0 ? voeg(regels, na + 1, leeg(), r) : null),
      r => (regels.length ? [...regels, leeg(), r] : [r]),
      r => [r, leeg(), ...regels],
    ];
  }

  /* ---------- bewerkingen (op een vers geopend bestand) ---------- */

  /* Nieuw item. v = { titel, datum, tot, tijd, soort: 'activiteit' | 'overleg', heleWeek, week (alleen bij heleWeek), rood } */
  function voegToe(doc, planning, v) {
    const week = v.heleWeek ? planning.weken.find(w => w.id === v.week) : zoekWeek(planning, v.datum);
    if (!week) throw new BewerkFout('GEEN_WEEK', 'Die week staat niet in de planning.');
    if (!v.heleWeek && v.tot && zoekWeek(planning, v.tot) !== week) throw new BewerkFout('INVOER', 'Een item over meer dagen moet binnen één week vallen.');
    const ref = week.cellen[v.soort === 'overleg' ? 'overleg' : 'activiteiten'];
    const tekst = regelTekst(v);
    const regel = maakRegel(tekst, !!v.rood, doc.basisRpr(ref));
    const voor = itemsVan(doc, ref, doc.regels(ref), week, v.soort);
    const verwacht = itemsVan(doc, ref, [regel], week, v.soort);
    if (verwacht.length !== 1 || (!v.heleWeek && verwacht[0].heleWeek)) throw new BewerkFout('INVOER', 'De kalender kan deze tekst niet goed teruglezen. Pas de titel aan (begint hij met een datum of tijd?).');
    for (const plek of plekken(doc, ref, doc.regels(ref), week, v.soort, v.heleWeek ? null : v.datum)) {
      const nieuw = plek(regel);
      if (!nieuw) continue;
      if (zelfde(itemsVan(doc, ref, nieuw, week, v.soort), [...voor, ...verwacht])) {
        doc.zetRegels(ref, nieuw);
        return { cel: ref, tekst };
      }
    }
    throw new BewerkFout('PLAATSING', 'Kon het item niet netjes in de cel zetten zonder andere regels te veranderen.');
  }

  function weekVanItem(planning, item) {
    const w = planning.weken.find(x => x.id === item.week);
    if (!w) throw new BewerkFout('VERANDERD', 'Deze week staat niet meer in de planning. Ververs de kalender.');
    return w;
  }

  function verwijder(doc, planning, item) {
    const week = weekVanItem(planning, item), ref = item.bron.cel;
    const regels = doc.regels(ref);
    const nrs = vindRegels(regels, item);
    const voor = itemsVan(doc, ref, regels, week, item.soort);
    const weg = voor.filter(it => it.bron.regels[0] === nrs[0]);
    const rest = voor.filter(it => it.bron.regels[0] !== nrs[0]);
    if (weg.length !== 1) throw new BewerkFout('VERANDERD', 'Dit item is intussen in Excel veranderd. Ververs de kalender en probeer het opnieuw.');
    // Regels direct eronder die alleen met een tijd beginnen ("13:00 Teamplan") horen bij de dag van dit item.
    // Zonder dit item zouden ze hun dag kwijtraken; ze krijgen de datum er dan zelf voor.
    let aangepast = regels;
    const dag = weg[0].datums[0];
    if (dag && weg[0].datums.length === 1) {
      aangepast = regels.slice();
      for (const it of rest) {
        const eerste = it.bron.regels[0];
        if (eerste > nrs[nrs.length - 1] && /^\s*\d{1,2}[:.]\d{2}/.test(tekstVan(regels[eerste])) && it.datums.length === 1 && it.datums[0] === dag
          && rest.filter(x => x.bron.regels[0] > nrs[nrs.length - 1] && x.bron.regels[0] < eerste).every(x => x.datums[0] === dag)) {
          const [s0, ...meer] = regels[eerste];
          aangepast[eerste] = [{ t: `${dagnaam(dag)} ${dm(dag)} ` + s0.t.replace(/^\s+/, ''), rpr: s0.rpr }, ...meer];
        }
      }
    }
    for (const nieuw of zonderRegels(aangepast, nrs)) {
      if (zelfde(itemsVan(doc, ref, nieuw, week, item.soort), rest)) { doc.zetRegels(ref, nieuw); return { cel: ref }; }
    }
    throw new BewerkFout('PLAATSING', 'Weghalen zou andere regels in de cel veranderen; pas dit liever in Excel zelf aan.');
  }

  /* Alleen de kleur: rood (nieuw) of zwart. */
  function kleur(doc, planning, item, rood) {
    const week = weekVanItem(planning, item), ref = item.bron.cel;
    const regels = doc.regels(ref);
    const nrs = vindRegels(regels, item);
    const basis = doc.basisRpr(ref);
    const nieuw = regels.map((r, i) => (nrs.includes(i) ? r.map(s => ({ t: s.t, rpr: metKleur(s.rpr, rood, basis) })) : r));
    const voor = itemsVan(doc, ref, regels, week, item.soort);
    const verwacht = voor.map(it => (it.bron.regels[0] === nrs[0] ? { ...it, nieuw: rood } : it));
    if (!zelfde(itemsVan(doc, ref, nieuw, week, item.soort), verwacht)) throw new BewerkFout('PLAATSING', 'Kleur aanpassen zou andere regels in de cel veranderen; pas dit liever in Excel zelf aan.');
    doc.zetRegels(ref, nieuw);
    return { cel: ref };
  }

  /* De kop van een week aanpassen: thema (bv. "Expo", "Open dag", meerdere regels mag) en lesweek.
   * v = { thema, lesweek, rood }. Een regel die verandert of nieuw is krijgt de kleur van v.rood; een regel die gelijk
   * blijft houdt zijn eigen stukken (dus ook rood/zwart per woord), behalve als v.rood uit staat: dan wordt alles zwart.
   * Thema/lesweek undefined = die cel niet aanraken. */
  function kop(doc, planning, weekId, v) {
    const w = planning.weken.find(x => x.id === weekId);
    if (!w) throw new BewerkFout('GEEN_WEEK', 'Die week staat niet (meer) in de planning.');
    const regelsUit = tekst => String(tekst).replace(/\r/g, '').split('\n').map(r => r.replace(/\s+$/, ''));
    const pasAan = (ref, tekst) => {
      const oud = doc.regels(ref), basis = doc.basisRpr(ref);
      const nieuw = regelsUit(tekst);
      while (nieuw.length && !nieuw[nieuw.length - 1]) nieuw.pop();
      const regels = nieuw.map((t, i) => {
        const was = oud[i];
        // ongewijzigde regel: zo laten; met rood uit alleen de rode stukken zwart maken
        if (was && tekstVan(was) === t) return v.rood ? was : was.map(s => (isRoodRpr(s.rpr) ? { t: s.t, rpr: metKleur(s.rpr, false, basis) } : s));
        return t ? maakRegel(t, !!v.rood, basis) : [];
      });
      const gelijk = JSON.stringify(regels) === JSON.stringify(oud);
      if (!gelijk) doc.zetRegels(ref, regels);
      return !gelijk;
    };
    const cellen = [];
    if (v.thema != null && pasAan(w.cellen.thema, v.thema)) cellen.push(w.cellen.thema);
    if (v.lesweek != null && w.cellen.lesweek && pasAan(w.cellen.lesweek, v.lesweek)) cellen.push(w.cellen.lesweek);
    return { cellen };
  }

  /* Controle: losse regels herschrijven (notatie of een foute dag/datum), in één keer.
   * lijst = [{ cel, nr, oud, nieuw, week, soort, datums? }]. Het aantal regels verandert nooit. Alleen het stuk tekst dat
   * verandert krijgt nieuwe opmaak (die van het eerste teken); de rest houdt zijn eigen stukken, dus rood blijft rood.
   * Per cel gecontroleerd: alle items blijven gelijk (datums, tijd, titel, nieuw), behalve de verwachte datums bij een
   * fout. Klopt een cel niet of is de regel intussen veranderd, dan wordt die cel overgeslagen. */
  function herschrijf(doc, planning, lijst) {
    const perCel = new Map();
    for (const r of lijst) { if (!perCel.has(r.cel)) perCel.set(r.cel, []); perCel.get(r.cel).push(r); }
    const cellen = [];
    let overgeslagen = 0;
    for (const [ref, rs] of perCel) {
      const week = planning.weken.find(w => w.id === rs[0].week);
      const regels = doc.regels(ref);
      const nieuw = regels.slice();
      const verwacht = new Map();
      let goed = !!week;
      for (const r of rs) {
        let nr = r.nr;
        if (!regels[nr] || tekstVan(regels[nr]) !== r.oud) {
          const t = regels.map((x, i) => (tekstVan(x) === r.oud ? i : -1)).filter(i => i >= 0);
          if (t.length !== 1) { goed = false; break; }
          nr = t[0];
        }
        nieuw[nr] = vervangTekst(regels[nr], r.nieuw);
        if (r.datums) verwacht.set(nr, r.datums);
      }
      if (goed) {
        const sig = (it, metDatums) => JSON.stringify([metDatums ? it.datums : null, it.tijd, it.titel, it.nieuw, it.heleWeek, it.bron.regels]);
        const voor = itemsVan(doc, ref, regels, week, rs[0].soort), na = itemsVan(doc, ref, nieuw, week, rs[0].soort);
        goed = voor.length === na.length && voor.every((v, i) => {
          const n = na[i], eerste = v.bron.regels[0];
          if (sig(v, false) !== sig(n, false)) return false;
          if (verwacht.has(eerste)) return JSON.stringify(n.datums) === JSON.stringify(verwacht.get(eerste));
          return JSON.stringify(v.datums) === JSON.stringify(n.datums);
        });
      }
      if (!goed) { overgeslagen += rs.length; continue; }
      doc.zetRegels(ref, nieuw);
      cellen.push(ref);
    }
    if (!cellen.length) throw new BewerkFout('VERANDERD', 'Geen enkele regel kon veilig aangepast worden; ververs de kalender en kijk opnieuw.');
    return { cellen, overgeslagen };
  }

  /* Tekst van een regel vervangen met behoud van opmaak: gelijk begin en eind houden hun stukken. */
  function vervangTekst(regel, nieuw) {
    const oud = tekstVan(regel);
    let b = 0;
    while (b < oud.length && b < nieuw.length && oud[b] === nieuw[b]) b++;
    let e = 0;
    while (e < oud.length - b && e < nieuw.length - b && oud[oud.length - 1 - e] === nieuw[nieuw.length - 1 - e]) e++;
    const stuk = (van, tot) => { // stukken van de oude regel tussen tekenpositie van en tot
      const uit = []; let pos = 0;
      for (const s of regel) {
        const a = Math.max(van, pos), z = Math.min(tot, pos + s.t.length);
        if (z > a) uit.push({ t: s.t.slice(a - pos, z - pos), rpr: s.rpr });
        pos += s.t.length;
      }
      return uit;
    };
    const rprOp = i => { let pos = 0; for (const s of regel) { if (i < pos + s.t.length) return s.rpr; pos += s.t.length; } return (regel[regel.length - 1] || {}).rpr || ''; };
    const midden = nieuw.slice(b, nieuw.length - e);
    const uit = [...stuk(0, b)];
    if (midden) uit.push({ t: midden, rpr: rprOp(Math.min(b, Math.max(0, oud.length - 1))) });
    uit.push(...stuk(oud.length - e, oud.length));
    const samen = [];
    for (const s of uit) { const v = samen[samen.length - 1]; if (v && v.rpr === s.rpr) v.t += s.t; else samen.push({ ...s }); }
    return samen;
  }

  /* Meerdere items tegelijk zwart/rood maken of weghalen, in één keer (één versie, één keer ongedaan maken).
   * actie = 'kleur' (met rood) of 'verwijderen'. Per cel: eerst alles op een kladversie van die cel; lukt dat helemaal
   * (elke stap controleert zichzelf, zie kleur en verwijder), dan pas de cel echt aanpassen. Lukt een cel niet, dan
   * wordt die cel overgeslagen en blijft hij zoals hij was. Weghalen van onder naar boven, zodat regelnummers kloppen. */
  function bulk(doc, planning, items, actie, rood) {
    const perCel = new Map();
    for (const it of items) { if (!perCel.has(it.bron.cel)) perCel.set(it.bron.cel, []); perCel.get(it.bron.cel).push(it); }
    const cellen = [];
    let overgeslagen = 0;
    for (const [ref, its] of perCel) {
      let klad = null;
      const laag = {
        ...doc,
        regels: r => (r === ref && klad ? klad : doc.regels(r)),
        zetRegels: (r, x) => { if (r !== ref) throw new BewerkFout('PLAATSING', 'Andere cel'); klad = x; },
      };
      try {
        if (actie === 'kleur') {
          // eerst alles in één keer (een rij rode regels die samen zwart worden), anders één voor één
          try { kleurSamen(laag, planning, its, rood); } catch (e) {
            if (!(e instanceof BewerkFout)) throw e;
            klad = null;
            for (const it of its) kleur(laag, planning, it, rood);
          }
        } else if (actie === 'verwijderen') {
          for (const it of its.slice().sort((a, b) => b.bron.regels[0] - a.bron.regels[0])) verwijder(laag, planning, it);
        } else throw new BewerkFout('INVOER', 'Onbekende actie ' + actie);
      } catch (e) {
        if (!(e instanceof BewerkFout) || e.code === 'INVOER') throw e;
        overgeslagen += its.length;
        continue;
      }
      if (klad) { doc.zetRegels(ref, klad); cellen.push(ref); }
    }
    if (!cellen.length && overgeslagen) throw new BewerkFout('VERANDERD', 'Geen enkel item kon veilig aangepast worden; ververs de kalender of pas het in Excel aan.');
    return { cellen, overgeslagen };
  }

  /* Kleur van meerdere items in dezelfde cel in één keer. */
  function kleurSamen(doc, planning, its, rood) {
    const week = weekVanItem(planning, its[0]), ref = its[0].bron.cel;
    const regels = doc.regels(ref), basis = doc.basisRpr(ref);
    const eerste = new Set(), alle = new Set();
    for (const it of its) { const nrs = vindRegels(regels, it); eerste.add(nrs[0]); for (const n of nrs) alle.add(n); }
    const nieuw = regels.map((r, i) => (alle.has(i) ? r.map(s => ({ t: s.t, rpr: metKleur(s.rpr, rood, basis) })) : r));
    const voor = itemsVan(doc, ref, regels, week, its[0].soort);
    const verwacht = voor.map(it => (eerste.has(it.bron.regels[0]) ? { ...it, nieuw: rood } : it));
    if (!zelfde(itemsVan(doc, ref, nieuw, week, its[0].soort), verwacht)) throw new BewerkFout('PLAATSING', 'Kleur aanpassen zou andere regels in de cel veranderen.');
    doc.zetRegels(ref, nieuw);
  }

  /* Wijzigen = oude regels weg, nieuwe regel erin (kan in een andere week of cel). */
  function wijzig(doc, planning, item, v) {
    verwijder(doc, planning, item);
    return voegToe(doc, planning, v);
  }

  /* Formulierwaarden van een bestaand item. */
  function waardenVan(item) {
    const d = item.datums;
    const reeks = d.length > 1 && d.every((x, i) => i === 0 || x === root.Planning.plusDagen(d[i - 1], 1));
    return {
      titel: item.titel || item.origineel.replace(/\s+/g, ' ').trim(),
      datum: d[0] || null,
      tot: d.length > 1 ? d[d.length - 1] : null,
      verspreid: d.length > 1 && !reeks, // "ma 31-08 of di 01-09": bij opslaan wordt het een reeks
      tijd: item.tijd || '',
      soort: item.soort,
      heleWeek: item.heleWeek,
      week: item.week,
      rood: item.nieuw,
    };
  }

  root.Bewerk = { open, regelTekst, maakRegel, metKleur, naarRegels, naarStukken, voegToe, verwijder, kleur, bulk, wijzig, kop, herschrijf, vervangTekst, waardenVan, BewerkFout };
})(typeof globalThis !== 'undefined' ? globalThis : this);
