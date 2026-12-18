/* Maandkalender van de jaarplanning, met bewerken.
 *
 * Opslag (alleen op deze computer):
 *  - chrome.storage.local `bron`     { link }             : link naar het Excel-bestand, opgeschoond (site + bestands-ID)
 *  - chrome.storage.local `cache`    { link, tijd, meta, data } : laatst opgehaalde planning, zodat de kalender meteen iets toont
 *  - chrome.storage.local `weergave` { labels, toon, weergave, weekend, gekanteld }   (weergave: week|maand|periode|jaar|lijst)
 *  - chrome.storage.local `wachtrij` [ bewerking ]        : wijzigingen die nog naar Excel moeten
 *  - chrome.storage.local `checklistKlaar` { sleutel: datum | { datum, item: { id, tekst } } | false } : afgewerkte
 *    checklistpunten (alleen hier, niet in Excel); false = hier uitgevinkt terwijl Excel een vinkje heeft
 *  - chrome.storage.local `checklistNee` { sleutel: [regel] } : afgewezen voorstellen per checklistpunt (✕), regel = originele
 *    regel van het item in kleine letters (blijft gelijk als het item een rij verschuift)
 * Namen uit de planning blijven op deze computer; er gaat niets naar een andere plek dan SharePoint.
 *
 * Bewerken: elke wijziging gaat eerst in de wachtrij en wordt meteen (als "wacht op Excel") in de kalender getoond.
 * De wachtrij schrijft één voor één naar Excel (Opslaan.voerUit). Heeft iemand de planning open in Excel Online, dan
 * houdt SharePoint het bestand op slot (423) en probeert de wachtrij het elke minuut opnieuw.
 */
(() => {
  'use strict';

  const $ = id => document.getElementById(id);
  const DAGNAMEN = ['ma', 'di', 'wo', 'do', 'vr', 'za', 'zo'];
  const DAG_LANG = new Intl.DateTimeFormat('nl-NL', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC' });
  const MAAND = new Intl.DateTimeFormat('nl-NL', { month: 'long', year: 'numeric', timeZone: 'UTC' });
  const TIJD = new Intl.DateTimeFormat('nl-NL', { hour: '2-digit', minute: '2-digit' });
  const DAG_KORT = new Intl.DateTimeFormat('nl-NL', { day: 'numeric', month: 'short' });
  const VERVERS_NA = 5 * 60 * 1000;
  const OPNIEUW_NA = 60 * 1000;
  const OPNIEUW_CODES = ['VERGRENDELD', 'CONFLICT', 'NETWERK', 'SERVER'];

  const staat = {
    bron: null,          // { link, site, id | pad }
    planning: null,      // { blad, weken, items, periodes, problemen }
    meta: null,
    tijd: 0,
    weergave: 'maand',   // 'week' | 'maand' | 'periode' | 'jaar'
    datum: null,         // 'jjjj-mm-dd': de dag waar de weergave omheen staat
    labels: { activiteit: true, vergadering: true, student: true }, // welke labels zichtbaar zijn
    weekend: true,       // za en zo tonen
    gekanteld: false,    // periode: weken als kolommen
    toon: { nieuw: true, gewoon: true }, // rode (nieuwe) en zwarte items tonen; alleen nieuw = gewoon uit
    zoek: '',
    bezig: false,        // ophalen of opslaan loopt
    wachtrij: [],        // [{ id, soort, v?, item?, rood?, terug?, omschrijving, status: 'wacht'|'slot'|'mislukt', fout? }]
    laatste: null,       // { terug, omschrijving } van de laatst opgeslagen wijziging (ongedaan maken)
    bewerk: null,        // item dat in het formulier staat (null = nieuw)
    selectie: new Set(), // ids van geselecteerde items (Ctrl+klik, of de vinkjes in de lijst)
  };
  let opnieuwTimer = null, toastTimer = null;
  /* SharePoint weigert opslaan vanaf de extensiepagina: dan via een SharePoint-tabblad (lib/tabschrijf.js).
   * Is dat één keer nodig geweest, dan meteen zo (scheelt een geweigerde poging per wijziging). */
  let viaTabNodig = false;
  const OPSLAAN = {
    viaTab: async (...a) => { const r = await TabSchrijf.schrijf(...a); viaTabNodig = true; return r; },
    viaTabEerst: () => viaTabNodig,
  };

  /* ---------- datumhulpjes (UTC, als 'jjjj-mm-dd') ---------- */
  const vandaag = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
  const alsDatum = s => new Date(s + 'T00:00:00Z');
  const plus = (s, n) => Planning.plusDagen(s, n);
  const maandStart = s => s.slice(0, 8) + '01';
  function volgendeMaand(s, n) {
    const d = alsDatum(maandStart(s));
    d.setUTCMonth(d.getUTCMonth() + n);
    return d.toISOString().slice(0, 10);
  }
  const maandagVan = s => plus(s, -Planning.dagVanWeek(s));
  const dagenTussen = (a, b) => Math.round((alsDatum(b) - alsDatum(a)) / 86400000);

  /* ---------- opstarten ---------- */
  async function start() {
    const { bron, cache, weergave, wachtrij, checklistKlaar, checklistVerberg, checklistNee } = await chrome.storage.local.get(['bron', 'cache', 'weergave', 'wachtrij', 'checklistKlaar', 'checklistVerberg', 'checklistNee']);
    staat.klaar = checklistKlaar || {};
    staat.verbergKlaar = !!checklistVerberg;
    staat.nee = checklistNee || {};
    if (weergave) {
      if (weergave.toon) staat.toon = { nieuw: weergave.toon.nieuw !== false, gewoon: weergave.toon.gewoon !== false };
      else if (weergave.alleenNieuw) staat.toon.gewoon = false; // oude instelling
      if (WEERGAVEN[weergave.weergave]) staat.weergave = weergave.weergave;
      if (weergave.labels) for (const k of Object.keys(LABELS)) staat.labels[k] = weergave.labels[k] !== false;
      else if (weergave.overleg === false) staat.labels.vergadering = staat.labels.student = false; // oude instelling
      staat.weekend = weergave.weekend !== false;
      staat.gekanteld = !!weergave.gekanteld;
    }
    maakLabelKnoppen();
    $('toonWeekend').checked = staat.weekend;
    leesAdres();
    koppel();

    if (bron && bron.link) staat.bron = { link: bron.link, ...Bron.leesLink(bron.link) };
    if (cache && cache.data && staat.bron && cache.link === staat.bron.link) {
      staat.planning = cache.data; staat.meta = cache.meta; staat.tijd = cache.tijd;
    }
    staat.wachtrij = Array.isArray(wachtrij) ? wachtrij : [];
    teken();
    if (!staat.bron) openInstellingen();
    else { await vernieuw(); verwerk(); }
  }

  /* Adres: ?weergave=week&datum=2026-08-24, of (oud) ?maand=2026-08. */
  function leesAdres() {
    const q = new URLSearchParams(location.search);
    const oud = /^\d{4}-\d{2}$/.exec(q.get('maand') || '');
    if (oud) { staat.weergave = 'maand'; staat.datum = oud[0] + '-01'; return; }
    if (WEERGAVEN[q.get('weergave')]) staat.weergave = q.get('weergave');
    staat.datum = /^\d{4}-\d{2}-\d{2}$/.test(q.get('datum') || '') ? q.get('datum') : vandaag();
  }

  function koppel() {
    $('vorige').onclick = () => stap(-1);
    $('volgende').onclick = () => stap(1);
    $('vandaag').onclick = () => {
      if (staat.weergave === 'lijst') { teken.gescrold = false; naar(vandaag()); return; } // de lijst scrolt zelf
      teken.gescrold = true; naar(vandaag()); naarVandaagScrollen();
    };
    $('kantel').onclick = () => { staat.gekanteld = !staat.gekanteld; teken.gescrold = false; bewaarWeergave(); teken(); };
    $('toonWeekend').onchange = e => { staat.weekend = e.target.checked; bewaarWeergave(); teken(); };
    for (const b of document.querySelectorAll('#weergaven button')) b.onclick = () => kiesWeergave(b.dataset.w);
    $('vernieuw').onclick = async () => { await vernieuw(); verwerk(); };
    $('nieuwKnop').onclick = () => {
      const b = bereik();
      openFormulier(null, { datum: b && b.bevat(vandaag()) ? vandaag() : (b ? b.eersteDag : staat.datum) });
    };
    $('instellingenKnop').onclick = openInstellingen;
    $('zoek').oninput = e => { staat.zoek = e.target.value.trim().toLowerCase(); teken(); };
    $('annuleer').onclick = () => $('instellingen').close();
    $('instellingenForm').onsubmit = slaInstellingenOp;
    koppelFormulier();
    koppelKop();
    koppelControle();
    $('wachtrijKnop').onclick = e => { e.stopPropagation(); wisselWachtrij(); };
    koppelSelectie();
    document.addEventListener('keydown', e => {
      // niet tijdens typen (zoeken, formulieren); wel na een klik op een vinkje
      if (e.target.closest('input[type=search], input[type=url], input[type=text], input[type=date], select, dialog, textarea') || e.ctrlKey || e.metaKey || e.altKey) return;
      if (e.key === 'ArrowLeft') $('vorige').click();
      else if (e.key === 'ArrowRight') $('volgende').click();
      else if (e.key === 't' || e.key === 'T') $('vandaag').click();
      else if (e.key === 'n' || e.key === 'N') { e.preventDefault(); $('nieuwKnop').click(); }
      else if (TOETS[e.key.toLowerCase()]) kiesWeergave(TOETS[e.key.toLowerCase()]);
      else if (e.key === 'Escape') { if ($('details').hidden && !rijOpen && staat.selectie.size) wisSelectie(); sluitDetails(); wisselWachtrij(false); }
    });
    document.addEventListener('click', e => {
      if (!$('details').hidden && !e.target.closest('#details, .item, .lijst-titel, .treffer')) sluitDetails();
      if (rijOpen && !e.target.closest('#wachtrij')) wisselWachtrij(false);
    });
    document.addEventListener('visibilitychange', async () => {
      if (document.visibilityState !== 'visible' || !staat.bron) return;
      if (Date.now() - staat.tijd > VERVERS_NA) await vernieuw();
      verwerk();
    });
    window.addEventListener('resize', sluitDetails);
    window.addEventListener('beforeunload', e => {
      if (staat.wachtrij.some(o => o.status !== 'mislukt')) { e.preventDefault(); e.returnValue = ''; }
    });
  }

  function naar(datum) {
    staat.datum = datum;
    history.replaceState(null, '', `?weergave=${staat.weergave}&datum=${datum}`);
    sluitDetails();
    teken();
  }

  function kiesWeergave(w) {
    if (!WEERGAVEN[w] || w === staat.weergave) return;
    // Blijf in de buurt: de week van vandaag als die in beeld is, anders de eerste week in beeld die in de planning staat.
    const b = bereik(), p = staat.planning;
    const inPlanning = p && b.rijen.find(r => r.ma && p.weken.some(x => x.maandag === r.ma));
    const anker = b.bevat(vandaag()) ? vandaag() : inPlanning ? inPlanning.ma : b.eersteDag;
    staat.weergave = w;
    teken.gescrold = false;
    bewaarWeergave();
    naar(anker);
  }

  /* Vorige/volgende: een week, een maand of een periode verder; het schooljaar staat in één bestand. */
  function stap(n) {
    const p = staat.planning;
    if (staat.weergave === 'week') naar(plus(maandagVan(staat.datum), 7 * n));
    else if (staat.weergave === 'maand') naar(volgendeMaand(staat.datum, n));
    else if (staat.weergave === 'periode' && p) {
      const lijst = periodesVan(p);
      const i = lijst.findIndex(x => x.naam === periodeVan(p, staat.datum).naam) + n;
      if (i >= 0 && i < lijst.length) naar(lijst[i].weken[0].maandag);
    }
  }

  function bewaarWeergave() {
    chrome.storage.local.set({ weergave: { labels: staat.labels, toon: staat.toon, weergave: staat.weergave, weekend: staat.weekend, gekanteld: staat.gekanteld } });
  }

  /* ---------- labels ----------
   * De categorie volgt uit de rij in Excel: activiteiten of vaste overleggen. In de overlegrij staan teamvergaderingen,
   * module-overleggen en studentbesprekingen; die laatste herkennen we aan "studentbespr" (gemeten in de planning). */
  const LABELS = {
    activiteit: { naam: 'Activiteiten', enkel: 'Activiteit' },
    vergadering: { naam: 'Vergaderingen', enkel: 'Vergadering' },
    student: { naam: 'Studentbesprekingen', enkel: 'Studentbespreking' },
  };
  const labelVan = it => it.soort !== 'overleg' ? 'activiteit' : /studentbespr/i.test(it.titel + ' ' + it.origineel) ? 'student' : 'vergadering';

  /* Labelknopjes: allemaal hetzelfde. Klik = tonen/verbergen. Ctrl+klik = alleen dit label (nog een keer = alles).
   * Nieuw werkt dwars op de andere labels: uit = rode items verbergen; Ctrl+klik = alleen rode items. */
  function maakLabelKnoppen() {
    const g = $('labels');
    g.replaceChildren();
    const knoppen = [...Object.entries(LABELS).map(([k, l]) => [k, l.naam]), ['nieuw', 'Nieuw']];
    for (const [k, naam] of knoppen) {
      const b = document.createElement('button');
      b.type = 'button'; b.dataset.label = k; b.className = 'labelknop ' + k + (k === 'nieuw' ? ' nieuwfilter' : '');
      b.innerHTML = '<span class="bol"></span>';
      const n = document.createElement('span'); n.className = 'naam'; n.textContent = naam; b.append(n);
      b.onclick = e => {
        if (e.ctrlKey || e.metaKey) alleenLabel(k);
        else if (k === 'nieuw') { staat.toon.nieuw = !staat.toon.nieuw; if (!staat.toon.nieuw) staat.toon.gewoon = true; }
        else staat.labels[k] = !staat.labels[k];
        zetLabelKnoppen(); bewaarWeergave(); teken();
      };
      g.append(b);
    }
    zetLabelKnoppen();
  }

  function alleenLabel(k) {
    const cats = Object.keys(LABELS);
    const allesAan = () => { for (const c of cats) staat.labels[c] = true; staat.toon = { nieuw: true, gewoon: true }; };
    if (k === 'nieuw') {
      const alAlleen = !staat.toon.gewoon && staat.toon.nieuw && cats.every(c => staat.labels[c]);
      allesAan();
      if (!alAlleen) staat.toon.gewoon = false;
    } else {
      const alAlleen = cats.every(c => staat.labels[c] === (c === k)) && staat.toon.nieuw && staat.toon.gewoon;
      allesAan();
      if (!alAlleen) for (const c of cats) staat.labels[c] = c === k;
    }
  }

  function zetLabelKnoppen() {
    for (const b of document.querySelectorAll('#labels .labelknop')) {
      const k = b.dataset.label, naam = b.textContent;
      const aan = k === 'nieuw' ? staat.toon.nieuw : staat.labels[k];
      const alleen = k === 'nieuw' ? !staat.toon.gewoon : Object.keys(LABELS).every(c => staat.labels[c] === (c === k));
      b.setAttribute('aria-pressed', String(aan));
      b.classList.toggle('alleen', aan && alleen);
      b.title = (aan && alleen ? 'Alleen ' + naam.toLowerCase() + ' · ' : '') + 'Klik: tonen of verbergen · Ctrl+klik: alleen ' + naam.toLowerCase();
    }
  }


  /* ---------- weergaven ---------- */
  /* "periode 2" -> "P2" (korter in de kop en de weekkolom) */
  const kortP = t => String(t || '').replace(/periode\s*(\d+)/gi, 'P$1');

  const WEERGAVEN = { week: 'Week', maand: 'Maand', periode: 'Periode', jaar: 'Schooljaar', lijst: 'Lijst', checklist: 'Checklist' };
  const TOETS = { w: 'week', m: 'maand', p: 'periode', j: 'jaar', l: 'lijst', c: 'checklist' };

  /* Periodes in volgorde, elk met zijn weken (op datum). */
  function periodesVan(p) {
    const uit = [];
    for (const w of p.weken.slice().sort((a, b) => a.maandag.localeCompare(b.maandag))) {
      let x = uit.find(q => q.naam === w.periode);
      if (!x) uit.push(x = { naam: w.periode, weken: [] });
      x.weken.push(w);
    }
    return uit;
  }

  /* De periode van een datum; valt die buiten de planning, dan de eerstvolgende (of de laatste). */
  function periodeVan(p, datum) {
    const lijst = periodesVan(p), ma = maandagVan(datum);
    return lijst.find(x => x.weken.some(w => w.maandag === ma))
      || lijst.find(x => x.weken[0].maandag > ma) || lijst[lijst.length - 1];
  }

  /* Wat er getekend wordt: rijen (een week of een kopje), de titel en welke dagen "erbij" horen. */
  function bereik() {
    const p = staat.planning, d = staat.datum;
    const metGaten = weken => {
      const rijen = [];
      weken.forEach((w, i) => {
        const gat = i ? dagenTussen(weken[i - 1].maandag, w.maandag) / 7 - 1 : 0;
        if (gat > 0) rijen.push({ kop: `${gat} ${gat === 1 ? 'week' : 'weken'} niet in de planning`, gat: true });
        rijen.push({ ma: w.maandag });
      });
      return rijen;
    };
    const vanTot = (a, b) => `${DAG_KORT.format(alsDatum(a))} – ${DAG_KORT.format(alsDatum(b))} ${b.slice(0, 4)}`;
    if (staat.weergave === 'week') {
      const ma = maandagVan(d), w = p && p.weken.find(x => x.maandag === ma);
      return {
        rijen: [{ ma }], eersteDag: ma, bevat: x => maandagVan(x) === ma, buiten: () => false,
        titel: (w ? `Week ${w.nr} · ` : '') + vanTot(ma, plus(ma, 6)),
      };
    }
    if (staat.weergave === 'maand' || !p || !p.weken.length) {
      const eerste = maandStart(d), laatste = plus(volgendeMaand(eerste, 1), -1), rijen = [];
      for (let ma = maandagVan(eerste); ma <= laatste; ma = plus(ma, 7)) rijen.push({ ma });
      return {
        rijen, eersteDag: eerste, bevat: x => x.slice(0, 7) === eerste.slice(0, 7), buiten: x => x.slice(0, 7) !== eerste.slice(0, 7),
        titel: MAAND.format(alsDatum(eerste)),
      };
    }
    if (staat.weergave === 'periode') {
      const per = periodeVan(p, d), ws = per.weken, eind = plus(ws[ws.length - 1].maandag, 6);
      return {
        rijen: metGaten(ws), eersteDag: ws[0].maandag, bevat: x => x >= ws[0].maandag && x <= eind, buiten: () => false,
        titel: `${kortP(hoofdletter(per.naam))} · week ${ws[0].nr} – ${ws[ws.length - 1].nr}`, sub: vanTot(ws[0].maandag, eind),
      };
    }
    // schooljaar (en de lijst): alle weken, met een kopje per periode
    const rijen = [];
    let eerste = null, laatste = null;
    for (const per of periodesVan(p)) {
      rijen.push({ kop: kortP(hoofdletter(per.naam)) + ` · week ${per.weken[0].nr} – ${per.weken[per.weken.length - 1].nr}` });
      if (laatste) {
        const gat = dagenTussen(laatste, per.weken[0].maandag) / 7 - 1;
        if (gat > 0) rijen.splice(rijen.length - 1, 0, { kop: `${gat} ${gat === 1 ? 'week' : 'weken'} niet in de planning`, gat: true });
      }
      rijen.push(...metGaten(per.weken));
      eerste = eerste || per.weken[0].maandag;
      laatste = per.weken[per.weken.length - 1].maandag;
    }
    const eind = plus(laatste, 6);
    return {
      rijen, eersteDag: eerste, bevat: x => x >= eerste && x <= eind, buiten: () => false,
      titel: (staat.weergave === 'checklist' ? 'Checklist · s' : 'S') + `chooljaar ${eerste.slice(0, 4)}-${eind.slice(0, 4)}`, sub: vanTot(eerste, eind),
    };
  }
  const hoofdletter = s => s.charAt(0).toUpperCase() + s.slice(1);

  /* ---------- ophalen ---------- */
  async function vernieuw() {
    if (!staat.bron || staat.bezig) return;
    staat.bezig = true;
    $('vernieuw').classList.add('draait');
    zetStatus('Ophalen…');
    try {
      const { buffer, meta } = await Bron.haal(staat.bron);
      const planning = await Planning.leesBestand(buffer);
      await zetPlanning(planning, meta);
      melding(null);
    } catch (e) {
      const code = e.code || (e.message === 'GEEN_PLANNING' ? 'GEEN_PLANNING' : /ZIP/.test(e.message) ? 'BESTAND' : 'ONBEKEND');
      const tekst = {
        GEEN_PLANNING: 'In dit bestand staan geen rijen met "week NN". Is dit de jaarplanning?',
        BESTAND: 'Het bestand kon niet gelezen worden als Excel-bestand.',
        ONBEKEND: 'Er ging iets mis bij het lezen van de planning.',
      }[code] || e.message;
      melding(tekst + (staat.planning ? ' Je ziet de versie van ' + wanneer(staat.tijd) + '.' : ''), 'fout', code,
        code === 'INLOG' ? { tekst: 'Open SharePoint', href: naarExcel(Bron.excelLink(staat.bron)) } : null);
      console.error('[Jaarplanning RV]', code, e);
    } finally {
      staat.bezig = false;
      $('vernieuw').classList.remove('draait');
      zetStatus();
    }
  }

  /* ---------- controle: notatie en foute datums ---------- */
  function inRij() { // items waar al iets voor in de wachtrij staat: niet controleren
    const ids = new Set();
    for (const op of staat.wachtrij) {
      if (op.item) ids.add(op.item.id);
      if (op.lijst) for (const r of op.lijst) ids.add(r.id);
      if (op.items) for (const it of op.items) ids.add(it.id);
    }
    return ids;
  }
  function controleVoorstellen() { return staat.planning ? Controle.zoek(staat.planning, inRij()) : []; }
  function tekenControleTeller() {
    const n = controleVoorstellen().filter(v => v.soort !== 'melding').length;
    $('controleTeller').hidden = !n;
    $('controleTeller').textContent = n > 99 ? '99+' : String(n);
    $('controleKnop').title = n ? `Controle: ${n} regels met andere notatie of foute datum` : 'Controle: alles klopt';
  }
  function openControle() {
    const lijst = controleVoorstellen();
    const groepen = [
      ['fout', 'Foute data', 'Dag en datum spreken elkaar tegen, of de datum valt niet in die week. Kies wat klopt.'],
      ['notatie', 'Notatie', 'Zelfde betekenis, andere schrijfwijze. Wordt: dag datum tijd titel, zoals "wo 4-11 14:00 Titel".'],
      ['melding', 'Alleen melden', 'Dit kan de kalender niet zelf oplossen; pas het in Excel aan.'],
    ];
    const doos = $('cLijst');
    doos.replaceChildren();
    const celLink = cel => {
      const a = document.createElement('a');
      a.href = naarExcel(Bron.excelLink(staat.bron, staat.planning.blad, cel));
      a.className = 'celref'; a.textContent = cel; a.title = 'Open deze cel in Excel';
      return a;
    };
    for (const [soort, kop, uitleg] of groepen) {
      const rij = lijst.filter(v => v.soort === soort);
      if (!rij.length) continue;
      const g = document.createElement('section');
      g.className = 'controlegroep ' + soort;
      g.innerHTML = '<h3></h3><p class="uitleg"></p>';
      g.querySelector('h3').textContent = `${kop} (${rij.length})`;
      g.querySelector('p').textContent = uitleg;
      rij.forEach((v, i) => {
        const r = document.createElement('div');
        r.className = 'controlerij';
        const wk = document.createElement('span'); wk.className = 'wk zacht'; wk.textContent = v.week ? 'wk ' + v.week.nr : '';
        if (soort === 'melding') {
          const t = document.createElement('span'); t.className = 'oud'; t.textContent = v.wat;
          r.append(wk, celLink(v.cel), t);
        } else {
          const oud = document.createElement('span'); oud.className = 'oud'; oud.textContent = v.oud;
          r.append(wk, celLink(v.cel), oud);
          if (soort === 'notatie') {
            const l = document.createElement('label'); l.className = 'keuze';
            const c = document.createElement('input'); c.type = 'checkbox'; c.checked = true; c.dataset.id = v.id; c.dataset.nieuw = v.nieuw;
            const n = document.createElement('span'); n.className = 'nieuw'; n.textContent = v.nieuw;
            l.append(c, ' → ', n); r.append(l);
          } else {
            const w = document.createElement('span'); w.className = 'wat'; w.textContent = v.wat;
            r.append(w);
            const keuzes = document.createElement('span'); keuzes.className = 'keuzes';
            const naam = 'k' + i;
            const opties = [{ label: 'laten', nieuw: '' }, ...v.keuzes.map(k => ({ label: (k.keuze === 'datum' ? 'datum klopt: ' : 'dag klopt: ') + k.nieuw, nieuw: k.nieuw, datums: k.datums }))];
            for (const [j, o] of opties.entries()) {
              const l = document.createElement('label'); l.className = 'keuze';
              const c = document.createElement('input'); c.type = 'radio'; c.name = naam; c.checked = j === 0;
              c.dataset.id = v.id; c.dataset.nieuw = o.nieuw; if (o.datums) c.dataset.datums = JSON.stringify(o.datums);
              l.append(c, ' ' + o.label); keuzes.append(l);
            }
            if (!v.keuzes.length) keuzes.append(Object.assign(document.createElement('span'), { className: 'zacht', textContent: 'geen voorstel; pas het in Excel aan' }));
            r.append(keuzes);
          }
        }
        g.append(r);
      });
      doos.append(g);
    }
    if (!lijst.length) doos.textContent = 'Alles klopt: geen afwijkende notatie of foute datums gevonden.';
    $('cSamen').textContent = lijst.length ? `· ${lijst.filter(v => v.soort !== 'melding').length} regels` : '';
    staat.controle = new Map(lijst.filter(v => v.id).map(v => [v.id, v]));
    $('cAlles').textContent = 'Alle notatie uitvinken';
    $('cAlles').hidden = !lijst.some(v => v.soort === 'notatie');
    telControle();
    $('controleDialoog').showModal();
  }
  function gekozenControle() {
    const uit = [];
    for (const c of document.querySelectorAll('#cLijst input:checked')) {
      if (!c.dataset.nieuw) continue;
      const v = staat.controle.get(c.dataset.id);
      if (!v) continue;
      uit.push({ id: v.id, cel: v.cel, nr: v.nr, oud: v.oud, nieuw: c.dataset.nieuw, week: v.week.id, soort: v.item.soort,
        datums: c.dataset.datums ? JSON.parse(c.dataset.datums) : undefined });
    }
    return uit;
  }
  function telControle() {
    const n = gekozenControle().length;
    $('cDoe').textContent = n ? `${n} ${n === 1 ? 'regel' : 'regels'} kloppend maken` : 'Kloppend maken';
    $('cDoe').disabled = !n;
  }
  function koppelControle() {
    $('controleKnop').onclick = openControle;
    $('cSluit').onclick = () => $('controleDialoog').close();
    $('cLijst').onchange = telControle;
    $('cAlles').onclick = () => {
      const vinkjes = [...document.querySelectorAll('#cLijst .notatie input[type=checkbox]')];
      const aan = !vinkjes.every(c => c.checked);
      for (const c of vinkjes) c.checked = aan;
      $('cAlles').textContent = aan ? 'Alle notatie uitvinken' : 'Alle notatie aanvinken';
      telControle();
    };
    $('cDoe').onclick = () => {
      const lijst = gekozenControle();
      $('controleDialoog').close();
      if (!lijst.length) return;
      zetInRij({ soort: 'controle', lijst, omschrijving: `${lijst.length} ${lijst.length === 1 ? 'regel' : 'regels'} kloppend gemaakt` });
    };
  }

  async function zetPlanning(planning, meta) {
    staat.planning = planning; staat.tijd = Date.now();
    if (meta) staat.meta = meta;
    await chrome.storage.local.set({ cache: { link: staat.bron.link, tijd: staat.tijd, meta: staat.meta, data: planning } });
    teken();
  }

  function wanneer(t) {
    if (!t) return '';
    const d = new Date(t), nu = new Date();
    return d.toDateString() === nu.toDateString() ? 'vandaag ' + TIJD.format(d) : DAG_KORT.format(d) + ' ' + TIJD.format(d);
  }

  function zetStatus(tekst) {
    const s = $('status');
    // de tekst staat (klein) naast de knop; de volledige uitleg in de tooltip van de vernieuwknop
    queueMicrotask(() => { $('vernieuw').title = 'Opnieuw ophalen uit Excel' + (s.textContent ? ' · ' + s.textContent : '') + (s.title ? '\n' + s.title : ''); });
    if (tekst) { s.textContent = tekst; return; }
    if (!staat.tijd) { s.textContent = ''; return; }
    s.textContent = wanneer(staat.tijd).replace(/^vandaag /, ''); // kort; 'Opgehaald …' staat in de tooltip
    const gewijzigd = staat.meta && staat.meta.TimeLastModified ? new Date(staat.meta.TimeLastModified) : null;
    s.title = 'Opgehaald ' + wanneer(staat.tijd) + (gewijzigd ? '\nExcel laatst gewijzigd: ' + DAG_KORT.format(gewijzigd) + ' ' + TIJD.format(gewijzigd) : '');
  }

  function melding(tekst, soort, code, actie) {
    const m = $('melding');
    if (!tekst) { m.hidden = true; return; }
    m.className = 'melding' + (soort ? ' ' + soort : '');
    m.textContent = tekst;
    if (actie) {
      const a = document.createElement('a');
      a.href = actie.href; a.target = '_blank'; a.rel = 'noopener'; a.textContent = actie.tekst; a.style.marginLeft = '8px';
      m.append(a);
    }
    if (code) { const c = document.createElement('code'); c.textContent = '[' + code + ']'; m.append(c); }
    m.hidden = false;
  }

  function toast(tekst, actie) {
    const t = $('toast');
    t.replaceChildren(document.createTextNode(tekst));
    if (actie) {
      const b = document.createElement('button');
      b.type = 'button'; b.className = 'knop klein'; b.textContent = actie.tekst;
      b.onclick = () => { t.hidden = true; actie.doe(); };
      t.append(b);
    }
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { t.hidden = true; }, 10000);
  }

  /* ---------- wachtrij ---------- */
  async function bewaarWachtrij() {
    await chrome.storage.local.set({ wachtrij: staat.wachtrij });
    tekenWachtrij();
  }

  async function zetInRij(op) {
    op.id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    op.status = 'wacht';
    staat.wachtrij.push(op);
    await bewaarWachtrij();
    sluitDetails();
    teken();
    verwerk();
  }

  function bewerkingVoor(op) {
    switch (op.soort) {
      case 'toevoegen': return (d, p) => Bewerk.voegToe(d, p, op.v);
      case 'wijzigen': return (d, p) => Bewerk.wijzig(d, p, op.item, op.v);
      case 'verwijderen': return (d, p) => Bewerk.verwijder(d, p, op.item);
      case 'kleur': return (d, p) => Bewerk.kleur(d, p, op.item, op.rood);
      case 'kop': return (d, p) => Bewerk.kop(d, p, op.week, op.v);
      case 'controle': return (d, p) => Bewerk.herschrijf(d, p, op.lijst);
      case 'bulk': return (d, p) => Bewerk.bulk(d, p, op.items, op.actie, op.rood);
      case 'terug': return Opslaan.terugBewerking(op.terug);
      default: throw new Error('Onbekende bewerking ' + op.soort);
    }
  }

  async function verwerk() {
    if (staat.bezig || !staat.bron) return;
    const open = () => staat.wachtrij.filter(o => o.status !== 'mislukt');
    if (!open().length) { tekenWachtrij(); return; }
    staat.bezig = true;
    clearTimeout(opnieuwTimer);
    $('vernieuw').classList.add('draait');
    zetStatus('Opslaan in Excel…');
    let wachten = false;
    try {
      for (const op of open()) {
        try {
          const uit = await Opslaan.voerUit(staat.bron, bewerkingVoor(op), OPSLAAN);
          staat.wachtrij = staat.wachtrij.filter(o => o !== op);
          if (uit.terug) {
            staat.laatste = op.soort === 'terug' ? null : { terug: uit.terug, omschrijving: op.omschrijving };
            await zetPlanning(uit.planning);
            const over = uit.resultaat && uit.resultaat.overgeslagen;
            toast((op.soort === 'terug' ? 'Ongedaan gemaakt: ' : 'Opgeslagen in Excel: ') + op.omschrijving
              + (over ? ` (${over} overgeslagen: die konden niet veilig aangepast worden, pas ze in Excel aan)` : ''),
              staat.laatste ? { tekst: 'Ongedaan maken', doe: maakOngedaan } : null);
          }
          await bewaarWachtrij();
        } catch (e) {
          console.error('[Jaarplanning RV] opslaan', op.soort, e);
          if (OPNIEUW_CODES.includes(e.code)) {
            op.status = 'slot'; op.fout = e.code === 'VERGRENDELD'
              ? 'De planning is open in Excel (bij jou of een collega). Opslaan gebeurt vanzelf zodra hij dicht is.'
              : e.message + ' Ik probeer het zo opnieuw.';
            wachten = true;
            await bewaarWachtrij();
            break; // volgorde bewaren: de rest wacht ook
          }
          if (e.code === 'INLOG' || e.code === 'GEEN_RECHT') {
            op.status = 'slot'; op.fout = e.message; wachten = true;
            await bewaarWachtrij();
            melding(e.message, 'fout', e.code, { tekst: 'Open SharePoint', href: naarExcel(Bron.excelLink(staat.bron)) });
            break;
          }
          op.status = 'mislukt'; op.fout = e.message || String(e);
          await bewaarWachtrij();
        }
      }
    } finally {
      staat.bezig = false;
      $('vernieuw').classList.remove('draait');
      zetStatus();
      teken();
      if (wachten) opnieuwTimer = setTimeout(verwerk, OPNIEUW_NA);
    }
  }

  function maakOngedaan() {
    if (!staat.laatste) return;
    const { terug, omschrijving } = staat.laatste;
    staat.laatste = null;
    zetInRij({ soort: 'terug', terug, omschrijving });
  }

  /* Wachtrij: een rond knopje rechtsonder met een teller (springt niets in de kalender), met een lijstje dat uitklapt.
   * Blauw en draaiend = bezig met opslaan, oranje = wacht (bestand open in Excel), rood = er is iets mislukt. */
  let rijOpen = false;
  function tekenWachtrij() {
    const doos = $('wachtrij'), knop = $('wachtrijKnop'), lijstEl = $('wachtrijLijst');
    const rij = staat.wachtrij;
    if (!rij.length) { doos.hidden = true; rijOpen = false; return; }
    doos.hidden = false;
    const open = rij.filter(o => o.status !== 'mislukt'), mis = rij.filter(o => o.status === 'mislukt');
    const slot = open.find(o => o.status === 'slot');
    const toestand = mis.length ? 'mislukt' : slot ? 'slot' : 'bezig';
    knop.className = 'wachtrijknop ' + toestand + (toestand === 'bezig' && staat.bezig ? ' draait' : '');
    $('wachtrijTeller').textContent = String(rij.length);
    const kopTekst = open.length
      ? `${open.length} ${open.length === 1 ? 'wijziging wacht' : 'wijzigingen wachten'} op Excel. ` + (slot ? slot.fout : 'Bezig met opslaan…')
      : '';
    const misTekst = mis.length ? `${mis.length} ${mis.length === 1 ? 'wijziging kon' : 'wijzigingen konden'} niet worden opgeslagen.` : '';
    knop.title = [kopTekst, misTekst].filter(Boolean).join(' ');
    knop.setAttribute('aria-expanded', String(rijOpen));
    lijstEl.hidden = !rijOpen;
    lijstEl.replaceChildren();
    const kop = document.createElement('div');
    kop.className = 'wachtrij-kop';
    kop.textContent = [kopTekst, misTekst].filter(Boolean).join(' ');
    if (open.length && slot) {
      const b = document.createElement('button');
      b.type = 'button'; b.className = 'knop klein'; b.textContent = 'Nu proberen';
      b.onclick = () => verwerk();
      kop.append(b);
    }
    lijstEl.append(kop);
    const ul = document.createElement('ul');
    for (const op of rij) {
      const li = document.createElement('li');
      li.className = op.status;
      const t = document.createElement('span');
      t.textContent = op.omschrijving + (op.status === 'mislukt' ? ' — ' + op.fout : '');
      li.append(t);
      if (op.status !== 'wacht' || !staat.bezig) {
        const weg = document.createElement('button');
        weg.type = 'button'; weg.className = 'knop klein'; weg.textContent = 'Weggooien';
        weg.title = 'Deze wijziging niet meer opslaan';
        weg.onclick = async () => { staat.wachtrij = staat.wachtrij.filter(o => o !== op); await bewaarWachtrij(); teken(); };
        li.append(weg);
      }
      ul.append(li);
    }
    lijstEl.append(ul);
  }
  function wisselWachtrij(open = !rijOpen) { rijOpen = open; tekenWachtrij(); }

  /* Wat de kalender toont: de planning plus de wijzigingen die nog in de wachtrij staan. */
  function zichtbareItems() {
    const p = staat.planning;
    const verborgen = new Set(), extra = [], aangepast = new Map();
    for (const op of staat.wachtrij) {
      if (op.status === 'mislukt') continue;
      if (op.soort === 'toevoegen') extra.push(spookVan(op.v, op));
      else if (op.soort === 'wijzigen') { verborgen.add(op.item.id); extra.push(spookVan(op.v, op)); }
      else if (op.soort === 'verwijderen') aangepast.set(op.item.id, { weg: true, wacht: true });
      else if (op.soort === 'kleur') aangepast.set(op.item.id, { nieuw: op.rood, wacht: true });
      else if (op.soort === 'controle') for (const r of op.lijst) aangepast.set(r.id, { wacht: true });
      else if (op.soort === 'bulk') for (const it of op.items) aangepast.set(it.id, op.actie === 'kleur' ? { nieuw: op.rood, wacht: true } : { weg: true, wacht: true });
    }
    const uit = [];
    for (const it of p.items) {
      if (verborgen.has(it.id)) continue;
      uit.push(aangepast.has(it.id) ? { ...it, ...aangepast.get(it.id) } : it);
    }
    return uit.concat(extra);
  }

  function spookVan(v, op) {
    const datums = [];
    if (!v.heleWeek && v.datum) for (let d = v.datum; d <= (v.tot || v.datum) && datums.length < 60; d = plus(d, 1)) datums.push(d);
    let origineel = v.titel;
    try { origineel = Bewerk.regelTekst(v); } catch { /* toon de titel */ }
    return {
      id: 'wacht:' + op.id, spook: true, wacht: true, soort: v.soort === 'overleg' ? 'overleg' : 'activiteit',
      datums, heleWeek: !!v.heleWeek, tijd: v.tijd || null, titel: v.titel, origineel, nieuw: !!v.rood, let_op: [],
      week: v.heleWeek ? v.week : maandagVan(v.datum), bron: { cel: '', regels: [] },
    };
  }

  /* ---------- tekenen ---------- */
  /** Tekst als stukken, met het zoekwoord in een <mark> (geel oplichten). Zonder zoekwoord gewoon de tekst. */
  function metZoekwoord(tekst) {
    if (!staat.zoek) return [tekst];
    const stukken = [], laag = tekst.toLowerCase(), n = staat.zoek.length;
    let i = 0, j;
    while ((j = laag.indexOf(staat.zoek, i)) >= 0) {
      if (j > i) stukken.push(tekst.slice(i, j));
      const m = document.createElement('mark'); m.className = 'zoekwoord'; m.textContent = tekst.slice(j, j + n);
      stukken.push(m); i = j + n;
    }
    if (i < tekst.length) stukken.push(tekst.slice(i));
    return stukken;
  }

  /** Zoeken zichtbaar maken: body.zoekt (andere items vervagen), zoekveld geel, teller in het veld (treffers in beeld). */
  function tekenZoekTeller() {
    const z = !!staat.zoek, teller = $('zoekTeller');
    document.body.classList.toggle('zoekt', z);
    $('zoek').classList.toggle('actief', z);
    teller.hidden = !z;
    if (!z) return;
    const n = staat.weergave === 'lijst' ? document.querySelectorAll('#lijst .lijstrij').length
      : staat.weergave === 'checklist' ? document.querySelectorAll('#checklist .checkrij').length
      : document.querySelectorAll('#raster .item.zoektreffer').length;
    teller.textContent = String(n);
    teller.classList.toggle('geen', !n);
    teller.title = n ? `${n} ${n === 1 ? 'treffer' : 'treffers'} in beeld` : 'Geen treffers in beeld';
  }

  /** Link naar Excel vanuit de kalender: excelknop.js laat die door (anders stuurt hij de Excel-pagina naar de kalender).
   * Ook een tijdstempel in storage, voor het geval SharePoint de parameter onderweg weglaat. */
  function naarExcel(url) { return url + (url.includes('?') ? '&' : '?') + 'jprv=excel'; }
  document.addEventListener('click', e => {
    if (e.target.closest && e.target.closest('a[href*="jprv=excel"]')) chrome.storage.local.set({ excelDoorlaten: Date.now() });
  }, true);

  function teken() {
    queueMicrotask(() => { try { tekenControleTeller(); } catch (e) { console.error(e); } });
    queueMicrotask(tekenZoekTeller);
    const b = bereik();
    $('maand').textContent = b.titel;
    $('maand').title = b.sub || '';
    document.body.dataset.weergave = staat.weergave;
    for (const k of document.querySelectorAll('#weergaven button')) k.setAttribute('aria-pressed', String(k.dataset.w === staat.weergave));
    $('kantel').hidden = staat.weergave !== 'periode';
    $('kantel').setAttribute('aria-pressed', String(staat.gekanteld));
    const kan = !['jaar', 'lijst', 'checklist'].includes(staat.weergave);
    $('vorige').disabled = $('volgende').disabled = !kan;
    const eenheid = { week: 'week', maand: 'maand', periode: 'periode', jaar: '', lijst: '', checklist: '' }[staat.weergave];
    $('vorige').title = kan ? `Vorige ${eenheid} (←)` : 'Het schooljaar staat helemaal in beeld';
    $('volgende').title = kan ? `Volgende ${eenheid} (→)` : 'Het schooljaar staat helemaal in beeld';
    $('openExcel').href = staat.bron ? naarExcel(Bron.excelLink(staat.bron)) : '#';
    $('openExcel').setAttribute('aria-disabled', String(!staat.bron));
    $('nieuwKnop').setAttribute('aria-disabled', String(!staat.planning));
    if (!staat.bezig) zetStatus();
    tekenWachtrij();

    const raster = $('raster'), leeg = $('leeg');
    raster.replaceChildren();
    $('lijst').hidden = true;
    $('checklist').hidden = true;
    ruimSelectieOp();
    if (!staat.planning) {
      raster.hidden = true; leeg.hidden = false;
      leeg.innerHTML = staat.bron
        ? '<h2>Planning ophalen…</h2><p>Even geduld.</p>'
        : '<h2>Nog geen planning gekoppeld</h2><p>Plak de link naar het Excel-bestand in de instellingen.</p>';
      return;
    }
    leeg.hidden = true;
    if (staat.weergave === 'lijst') { raster.hidden = true; tekenLijst(); return; }
    if (staat.weergave === 'checklist') { raster.hidden = true; tekenChecklist(); return; }
    raster.hidden = false;

    const p = staat.planning;
    const weekOp = new Map(p.weken.map(w => [w.maandag, metWachtendeKop(w)]));
    const standaardKleur = meestVoorkomend(p.weken.map(w => w.kleur).filter(Boolean));
    const opDag = new Map(), heleWeek = new Map();
    for (const it of zichtbareItems()) {
      if (!toonbaar(it)) continue;
      if (it.heleWeek) { push(heleWeek, it.week, it); continue; }
      for (const d of it.datums) push(opDag, d, it);
    }
    const dagen = staat.weekend ? [0, 1, 2, 3, 4, 5, 6] : [0, 1, 2, 3, 4];
    const ctx = { b, opDag, nu: vandaag() };
    const bijzonder = w => w && w.kleur && w.kleur !== standaardKleur;
    raster.classList.toggle('zonderweekend', !staat.weekend);
    const gekanteld = staat.weergave === 'periode' && staat.gekanteld;
    raster.classList.toggle('gekanteld', gekanteld);

    if (gekanteld) {
      // Weken als kolommen (zoals in Excel), dagen als rijen. Een gat in de planning = een smalle gestreepte kolom.
      const kolommen = b.rijen.filter(r => r.ma || r.gat);
      raster.style.gridTemplateColumns = 'minmax(56px, 70px) ' + kolommen.map(r => r.gat ? '28px' : 'minmax(150px, 1fr)').join(' ');
      raster.style.gridTemplateRows = 'auto ' + dagen.map(i => i >= 5 ? 'minmax(60px, auto)' : 'minmax(96px, auto)').join(' ');
      const hoek = document.createElement('div');
      hoek.className = 'dagkop hoek';
      raster.append(hoek);
      for (const r of kolommen) {
        if (r.gat) { const g = document.createElement('div'); g.className = 'gatkolom'; g.title = r.kop; g.style.gridRow = `1 / span ${dagen.length + 1}`; raster.append(g); continue; }
        const w = weekOp.get(r.ma);
        raster.append(weekCel(w, r.ma, heleWeek.get(r.ma) || []));
      }
      for (const i of dagen) {
        const k = document.createElement('div');
        k.className = 'dagkop rijkop'; k.textContent = DAGNAMEN[i]; k.setAttribute('role', 'rowheader');
        raster.append(k);
        for (const r of kolommen) {
          if (r.gat) continue;
          const w = weekOp.get(r.ma);
          raster.append(dagCel(plus(r.ma, i), i, w, bijzonder(w), ctx));
        }
      }
    } else {
      raster.style.gridTemplateColumns = '';
      for (const kop of ['Week', ...dagen.map(i => DAGNAMEN[i])]) {
        const k = document.createElement('div');
        k.className = 'dagkop'; k.textContent = kop; k.setAttribute('role', 'columnheader');
        raster.append(k);
      }
      const hoogte = { week: 'minmax(320px, 1fr)', maand: 'minmax(110px, 1fr)', periode: 'minmax(96px, auto)', jaar: 'minmax(72px, auto)' }[staat.weergave];
      const sjabloon = ['auto'];
      for (const rij of b.rijen) {
        if (rij.kop) {
          const k = document.createElement('div');
          k.className = 'tussenkop' + (rij.gat ? ' gat' : '');
          k.textContent = rij.kop;
          k.setAttribute('role', 'row');
          raster.append(k);
          sjabloon.push('auto');
          continue;
        }
        const ma = rij.ma;
        sjabloon.push(hoogte);
        const w = weekOp.get(ma);
        raster.append(weekCel(w, ma, heleWeek.get(ma) || []));
        for (const i of dagen) raster.append(dagCel(plus(ma, i), i, w, bijzonder(w), ctx));
      }
      raster.style.gridTemplateRows = sjabloon.join(' ');
    }
    // in de lange weergaven één keer naar vandaag scrollen (en altijd na de knop Vandaag)
    if ((staat.weergave === 'jaar' || staat.weergave === 'periode') && !teken.gescrold) {
      teken.gescrold = true;
      naarVandaagScrollen();
    }
  }

  /* Scrolt het raster zo dat vandaag (of de week van vandaag, of de eerstvolgende week) in beeld is. */
  function naarVandaagScrollen() {
    const raster = $('raster'), nu = vandaag(), ma = maandagVan(nu);
    const doel = raster.querySelector('.cel.vandaag')
      || raster.querySelector(`.cel.week[data-ma="${ma}"]`)
      || [...raster.querySelectorAll('.cel.week[data-ma]')].find(c => c.dataset.ma > ma);
    if (!doel) { raster.scrollTop = 0; raster.scrollLeft = 0; return; }
    const r = raster.getBoundingClientRect(), d = doel.getBoundingClientRect();
    const kop = raster.querySelector('.dagkop');
    const kopH = raster.classList.contains('gekanteld') ? 0 : (kop ? kop.offsetHeight : 0);
    const kopB = raster.classList.contains('gekanteld') ? (kop ? kop.offsetWidth : 0) : 0;
    raster.scrollTop += d.top - r.top - kopH - 8;
    raster.scrollLeft += d.left - r.left - kopB - 8;
    doel.classList.add('flits');
    setTimeout(() => doel.classList.remove('flits'), 1200);
  }

  function dagCel(d, i, w, bijzonder, { b, opDag, nu }) {
    const cel = document.createElement('div');
    cel.className = 'cel dag' + (b.buiten(d) ? ' buiten' : '') + (i >= 5 ? ' weekend' : '') + (d === nu ? ' vandaag' : '');
    cel.setAttribute('role', 'gridcell');
    cel.dataset.datum = d;
    if (bijzonder) cel.style.setProperty('--dagkleur', zacht(w.kleur));
    const nr = document.createElement('span');
    nr.className = 'dagnr';
    // buiten de maandweergave: bij maandag en de 1e de maand erbij, anders zie je niet waar je bent
    nr.textContent = staat.weergave !== 'maand' && (i === 0 || d.endsWith('-01')) ? DAG_KORT.format(alsDatum(d)) : String(+d.slice(8));
    nr.title = DAG_LANG.format(alsDatum(d));
    const kop = document.createElement('div');
    kop.className = 'celkop';
    kop.append(nr);
    if (w) {
      kop.append(plusKnop('Nieuw item op ' + DAG_LANG.format(alsDatum(d)), () => openFormulier(null, { datum: d })));
      maakDoel(cel, { datum: d });
      cel.ondblclick = e => { if (!e.target.closest('.item, button')) openFormulier(null, { datum: d }); };
    }
    cel.append(kop, lijst(sorteer(opDag.get(d) || [])));
    return cel;
  }

  function potloodKnop(label, doe) {
    const b = plusKnop(label, doe);
    b.classList.add('potlood');
    b.innerHTML = '<svg viewBox="0 0 20 20"><path d="M13.5 4.5l2 2L8 14l-2.8.8L6 12z"/></svg>';
    return b;
  }

  /* Een kopwijziging die nog in de wachtrij staat, alvast tonen. */
  function metWachtendeKop(w) {
    const op = staat.wachtrij.filter(o => o.soort === 'kop' && o.week === w.id && o.status !== 'mislukt').pop();
    if (!op) return w;
    const uit = { ...w, kopWacht: true };
    if (op.v.thema != null) { uit.thema = op.v.thema.trim(); uit.themaStukken = [{ t: op.v.thema.trim(), nieuw: !!op.v.rood }]; }
    if (op.v.lesweek != null) uit.lesweek = op.v.lesweek.trim();
    return uit;
  }

  /* ---------- weekkop bewerken ---------- */
  let kopWeek = null;
  function openKop(w) {
    if (w.kopWacht) { toast('Deze kop wacht nog op Excel; pas hem aan als die is opgeslagen.'); return; }
    kopWeek = w;
    $('kKop').textContent = `Week ${w.nr} · ${kortP(w.periode)}`;
    $('kThema').value = w.thema || '';
    $('kLesweek').value = w.lesweek || '';
    $('kRood').checked = true;
    $('kopDialoog').showModal();
    $('kThema').focus();
  }
  function koppelKop() {
    $('kAnnuleer').onclick = () => $('kopDialoog').close();
    $('kopForm').onsubmit = e => {
      e.preventDefault();
      const w = kopWeek;
      $('kopDialoog').close();
      if (!w) return;
      const v = { thema: $('kThema').value, lesweek: $('kLesweek').value, rood: $('kRood').checked };
      const zelfde = v.thema.trim() === (w.thema || '') && v.lesweek.trim() === (w.lesweek || '');
      if (zelfde && v.rood) return; // niets veranderd
      zetInRij({ soort: 'kop', week: w.id, v, omschrijving: zelfde ? `Week ${w.nr}: kop zwart gemaakt` : `Week ${w.nr}: kop aangepast` });
    };
  }

  function plusKnop(label, doe) {
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'plus'; b.title = label; b.setAttribute('aria-label', label);
    b.innerHTML = '<svg viewBox="0 0 20 20"><path d="M10 4.5v11M4.5 10h11"/></svg>';
    b.onclick = e => { e.stopPropagation(); doe(); };
    return b;
  }

  function weekCel(w, ma, items) {
    const cel = document.createElement('div');
    cel.className = 'cel week';
    cel.dataset.ma = ma;
    cel.setAttribute('role', 'rowheader');
    if (!w) {
      const nr = document.createElement('div');
      nr.className = 'lesweek'; nr.textContent = 'Niet in de planning';
      cel.append(nr);
      return cel;
    }
    if (w.kleur) cel.style.setProperty('--weekkleur', '#' + w.kleur);
    const nr = document.createElement('div');
    nr.className = 'weeknr';
    nr.textContent = 'Week ' + w.nr;
    const per = document.createElement('small'); per.textContent = kortP(w.periode);
    nr.append(per);
    const kop = document.createElement('div');
    kop.className = 'celkop';
    const knoppen = document.createElement('span');
    knoppen.className = 'kopknoppen';
    knoppen.append(potloodKnop('Kop van week ' + w.nr + ' aanpassen (thema, lesweek)', () => openKop(w)),
      plusKnop('Nieuw item voor de hele week ' + w.nr, () => openFormulier(null, { heleWeek: true, week: w.id, datum: w.maandag })));
    kop.append(nr, knoppen);
    cel.append(kop);
    if (w.lesweek) { const l = document.createElement('div'); l.className = 'lesweek bewerkbaar'; l.textContent = w.lesweek; l.title = 'Klik om de kop aan te passen'; l.onclick = () => openKop(w); cel.append(l); }
    if (w.thema) {
      const t = document.createElement('div');
      t.className = 'thema bewerkbaar' + (w.kopWacht ? ' wacht' : '');
      t.title = w.kopWacht ? 'Wacht op Excel' : 'Klik om de kop aan te passen';
      t.onclick = () => openKop(w);
      for (const s of (w.themaStukken && w.themaStukken.length ? w.themaStukken : [{ t: w.thema, nieuw: w.themaNieuw }])) {
        const span = document.createElement('span');
        span.textContent = s.t;
        if (s.nieuw) span.className = 'nieuw';
        t.append(span);
      }
      cel.append(t);
    }
    cel.append(lijst(items));
    maakDoel(cel, { heleWeek: true, week: w.id });
    return cel;
  }

  function lijst(items) {
    const ul = document.createElement('div');
    ul.className = 'items';
    for (const it of items) ul.append(itemKnop(it));
    return ul;
  }

  function itemKnop(it) {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'item ' + it.soort + ' label-' + labelVan(it) + (it.nieuw ? ' nieuw' : '') + (it.heleWeek ? ' heleweek' : '') + (it.let_op.length ? ' letop' : '')
      + (it.wacht ? ' wacht' : '') + (it.weg ? ' weg' : '') + (staat.selectie.has(it.id) ? ' gekozen' : '');
    b.dataset.id = it.id;
    const titel = it.titel || it.origineel.trim();
    if (staat.zoek && (titel + ' ' + it.origineel).toLowerCase().includes(staat.zoek)) b.classList.add('zoektreffer');
    if (it.tijd) { const t = document.createElement('span'); t.className = 'tijd'; t.textContent = it.tijd; b.append(t); }
    b.append(...metZoekwoord(titel));
    b.title = it.origineel.trim() + (it.nieuw ? '\n(nieuw)' : '') + (it.let_op.length ? '\nLet op: ' + it.let_op.join(', ') : '')
      + (it.wacht ? '\n(wacht op Excel)' : '\nCtrl+klik: selecteren');
    b.onclick = e => {
      e.stopPropagation();
      if ((e.ctrlKey || e.metaKey || e.shiftKey) && !it.wacht) { sluitDetails(); kies(it.id); return; }
      toonDetails(it, b);
    };
    if (!it.wacht) {
      b.draggable = true;
      b.ondragstart = e => {
        e.dataTransfer.setData('text/x-jaarplanning-item', it.id);
        e.dataTransfer.effectAllowed = 'move';
        sluitDetails();
        document.body.classList.add('slepen');
      };
      b.ondragend = () => document.body.classList.remove('slepen');
    }
    return b;
  }

  /* Neerzetten op een dag (of de weekkolom) = item verplaatsen. */
  function maakDoel(cel, doel) {
    cel.ondragover = e => {
      if (!e.dataTransfer.types.includes('text/x-jaarplanning-item')) return;
      e.preventDefault(); e.dataTransfer.dropEffect = 'move'; cel.classList.add('doel');
    };
    cel.ondragleave = () => cel.classList.remove('doel');
    cel.ondrop = e => {
      cel.classList.remove('doel');
      const id = e.dataTransfer.getData('text/x-jaarplanning-item');
      const it = staat.planning.items.find(x => x.id === id);
      if (!it) return;
      e.preventDefault();
      verplaats(it, doel);
    };
  }

  function verplaats(it, doel) {
    const v = Bewerk.waardenVan(it);
    if (doel.heleWeek) {
      if (it.heleWeek && it.week === doel.week) return;
      Object.assign(v, { heleWeek: true, week: doel.week, datum: doel.week, tot: null });
    } else {
      if (!it.heleWeek && it.datums[0] === doel.datum) return;
      const lengte = v.tot && v.datum ? dagenTussen(v.datum, v.tot) : 0;
      Object.assign(v, { heleWeek: false, datum: doel.datum, tot: lengte ? plus(doel.datum, lengte) : null });
    }
    v.rood = true; // gewijzigd = rood (afspraak)
    try { Bewerk.regelTekst(v); } catch (e) { toast(e.message); return; }
    zetInRij({ soort: 'wijzigen', item: kaal(it), v, omschrijving: `${titelVan(it)} verplaatst naar ${doel.heleWeek ? 'de hele week' : DAG_KORT.format(alsDatum(doel.datum))}` });
  }

  function sorteer(items) {
    return items.slice().sort((a, b) => (a.soort === b.soort ? 0 : a.soort === 'overleg' ? 1 : -1) || (a.tijd || '99').localeCompare(b.tijd || '99', 'nl', { numeric: true }));
  }

  const titelVan = it => '"' + (it.titel || it.origineel.trim()).slice(0, 40) + '"';
  /* Alleen wat de bewerking nodig heeft, zonder verwijzingen (gaat in chrome.storage). */
  const kaal = it => ({ id: it.id, week: it.week, soort: it.soort, datums: it.datums, heleWeek: it.heleWeek, tijd: it.tijd, titel: it.titel, origineel: it.origineel, nieuw: it.nieuw, bron: it.bron, let_op: [] });

  /* Volgt de labelknopjes (Activiteiten, Vergaderingen, Studentbesprekingen, Nieuw). */
  /* Staat alleen Nieuw aan (alle andere labels uit), dan alle rode items, van elk label. */
  const toonbaar = it => {
    if (!Object.keys(LABELS).some(k => staat.labels[k])) return staat.toon.nieuw && it.nieuw;
    return staat.labels[labelVan(it)] && (it.nieuw ? staat.toon.nieuw : staat.toon.gewoon);
  };

  /* ---------- selectie (meerdere items tegelijk) ----------
   * Ctrl+klik (of Shift+klik) op een item, de knop Selecteren in de details, of de vinkjes in de lijst. Onderaan
   * verschijnt een balk: Kopiëren (elk item op een eigen regel), Maak zwart, Maak rood, Verwijderen. Zwart/rood en
   * verwijderen gaan als één wijziging naar de wachtrij (één versie in Excel, één keer ongedaan maken). */
  function kies(id, aan = !staat.selectie.has(id)) {
    if (aan) staat.selectie.add(id); else staat.selectie.delete(id);
    zetGekozen();
  }
  function wisSelectie() { staat.selectie.clear(); zetGekozen(); }

  /* Alleen items die nu bestaan en niet op Excel wachten blijven geselecteerd. */
  function ruimSelectieOp() {
    if (!staat.selectie.size) return;
    const kan = new Set(staat.planning ? zichtbareItems().filter(it => !it.wacht).map(it => it.id) : []);
    for (const id of [...staat.selectie]) if (!kan.has(id)) staat.selectie.delete(id);
  }
  function gekozenItems() {
    return zichtbareItems().filter(it => staat.selectie.has(it.id) && !it.wacht).sort(opVolgorde);
  }

  /* Vinkjes, markering en de balk bijwerken zonder alles opnieuw te tekenen (de lijst springt dan niet). */
  function zetGekozen() {
    for (const el of document.querySelectorAll('[data-id]')) {
      const aan = staat.selectie.has(el.dataset.id);
      el.classList.toggle('gekozen', aan);
      const c = el.querySelector('input.kies');
      if (c) c.checked = aan;
    }
    for (const c of document.querySelectorAll('#lijst input.kiesgroep')) {
      const ids = JSON.parse(c.dataset.ids), n = ids.filter(id => staat.selectie.has(id)).length;
      c.checked = !!ids.length && n === ids.length; c.indeterminate = n > 0 && n < ids.length;
    }
    const its = gekozenItems(), n = its.length;
    $('selectie').hidden = !n;
    document.body.classList.toggle('met-selectie', !!n);
    if (!n) return;
    $('sTeller').textContent = `${n} ${n === 1 ? 'item' : 'items'} geselecteerd`;
    const rood = its.filter(it => it.nieuw).length;
    $('sZwart').hidden = !rood; $('sRood').hidden = rood === n;
    $('sZwart').textContent = rood < n ? `Maak zwart (${rood})` : 'Maak zwart';
    $('sRood').textContent = rood ? `Maak rood (${n - rood})` : 'Maak rood';
  }

  function koppelSelectie() {
    $('sWis').onclick = wisSelectie;
    $('sKopieer').onclick = () => kopieer(gekozenItems());
    $('sZwart').onclick = () => bulkActie('kleur', false);
    $('sRood').onclick = () => bulkActie('kleur', true);
    $('sWeg').onclick = () => bulkActie('verwijderen');
  }

  function bulkActie(actie, rood) {
    const its = gekozenItems().filter(it => actie !== 'kleur' || it.nieuw !== rood);
    if (!its.length) return;
    const n = its.length, wat = n === 1 ? titelVan(its[0]) : `${n} items`;
    if (actie === 'verwijderen' && !confirm(n === 1 ? `${wat} weghalen uit de jaarplanning?`
      : `${n} items weghalen uit de jaarplanning?\n\n` + its.slice(0, 12).map(kopieRegel).join('\n') + (n > 12 ? `\n… en nog ${n - 12}` : ''))) return;
    zetInRij({
      soort: 'bulk', actie, rood: !!rood, items: its.map(kaal),
      omschrijving: actie === 'kleur' ? `${wat} ${rood ? 'rood' : 'zwart'} gemaakt` : `${wat} weggehaald`,
    });
    wisSelectie();
  }

  /* Op datum: per week eerst de items voor de hele week, dan per dag op tijd. */
  const sleutel = it => (it.heleWeek || !it.datums.length ? it.week + ' 0' : it.datums[0] + ' 1 ' + (it.tijd || '99').padStart(5, '0'))
    + (it.soort === 'overleg' ? ' 1' : ' 0');
  const opVolgorde = (a, b) => sleutel(a).localeCompare(sleutel(b));

  const kortDag = d => `${DAGNAMEN[Planning.dagVanWeek(d)]} ${+d.slice(8)}-${+d.slice(5, 7)}`;
  function wanneerTekst(it) {
    const d = it.datums;
    if (it.heleWeek || !d.length) return '';
    if (d.length > 1 && d.every((x, i) => !i || x === plus(d[i - 1], 1))) return `${kortDag(d[0])} t/m ${kortDag(d[d.length - 1])}`;
    return d.map(kortDag).join(' en ');
  }
  /* Eén regel per item om te plakken: "wo 4-11 14:00 Titel", hele week: "week 45 Titel". */
  function kopieRegel(it) {
    const w = staat.planning.weken.find(x => x.id === it.week);
    const wanneer = wanneerTekst(it) || (w ? 'week ' + w.nr : '');
    return [wanneer, it.tijd, it.titel || it.origineel.replace(/\s+/g, ' ').trim()].filter(Boolean).join(' ');
  }

  async function kopieer(its) {
    if (!its.length) return;
    const tekst = its.map(kopieRegel).join('\n');
    try { await navigator.clipboard.writeText(tekst); } catch {
      const t = document.createElement('textarea');
      t.value = tekst; t.style.position = 'fixed'; t.style.opacity = '0';
      document.body.append(t); t.select(); document.execCommand('copy'); t.remove();
    }
    toast(`${its.length} ${its.length === 1 ? 'item' : 'items'} gekopieerd (elk op een eigen regel).`);
  }

  /* ---------- lijst ----------
   * Het hele schooljaar als tabel: per week een kopje, per item datum, tijd, titel, label en cel. Volgt de labelknopjes;
   * zoeken filtert hier (in plaats van markeren). Klik op een rij = selecteren (Shift = alles ertussen), klik op de titel
   * = details. Tekst selecteren en kopiëren werkt ook gewoon (tabel: plakt in Excel als kolommen). */
  let lijstVolgorde = [], laatsteKeuze = null;
  function tekenLijst() {
    const doos = $('lijst'), p = staat.planning;
    doos.hidden = false;
    const zoekTekst = it => ((it.titel || '') + ' ' + it.origineel).toLowerCase();
    const items = zichtbareItems().filter(it => toonbaar(it) && (!staat.zoek || zoekTekst(it).includes(staat.zoek)));
    const perWeek = new Map();
    for (const it of items) push(perWeek, it.week, it);
    const tabel = document.createElement('table');
    tabel.className = 'lijsttabel';
    const kop = document.createElement('thead');
    kop.innerHTML = '<tr><th class="k"><input type="checkbox" class="kiesgroep" aria-label="Alles selecteren"></th><th>Week</th><th>Wanneer</th><th>Tijd</th><th>Titel</th><th>Label</th><th>Cel</th></tr>';
    tabel.append(kop);
    lijstVolgorde = [];
    const kiesbaar = its => its.filter(it => !it.wacht).map(it => it.id);
    const groepVinkje = (c, ids) => {
      c.dataset.ids = JSON.stringify(ids); c.disabled = !ids.length;
      c.onchange = () => { const aan = !ids.every(id => staat.selectie.has(id)); for (const id of ids) kies(id, aan); };
    };
    const standaard = meestVoorkomend(p.weken.map(w => w.kleur).filter(Boolean));
    let periode = null;
    for (const w0 of p.weken.slice().sort((a, b) => a.maandag.localeCompare(b.maandag))) {
      const w = metWachtendeKop(w0);
      const its = (perWeek.get(w.id) || []).sort(opVolgorde);
      // bijzondere week (vakantie, finish, eindweek: andere kleur dan gewoon) = dunne gekleurde regel, ook zonder items
      const bijzonder = w.kleur && w.kleur !== standaard;
      const nieuwePeriode = w.periode !== periode;
      if (!its.length && !bijzonder && !nieuwePeriode) continue;
      const tb = document.createElement('tbody');
      tb.dataset.ma = w.maandag;
      if (nieuwePeriode) {
        periode = w.periode;
        const pr = document.createElement('tr'); pr.className = 'periodekop';
        const th = document.createElement('th'); th.colSpan = 7; th.textContent = kortP(hoofdletter(w.periode || ''));
        pr.append(th); tb.append(pr);
      }
      if (bijzonder) {
        const br = document.createElement('tr'); br.className = 'bijzonder';
        br.style.setProperty('--weekkleur', zacht(w.kleur));
        const th = document.createElement('th'); th.colSpan = 7;
        th.textContent = `wk ${w.nr} · ${DAG_KORT.format(alsDatum(w.maandag))}` + (w.thema ? ' · ' + w.thema.replace(/\s*\n\s*/g, ', ') : '');
        br.append(th); tb.append(br);
      }
      for (const it of its) tb.append(lijstRij(it, w));
      tabel.append(tb);
    }
    groepVinkje(kop.querySelector('input'), kiesbaar(items));
    const n = items.length;
    const samen = document.createElement('div');
    samen.className = 'lijstsamen';
    samen.textContent = n ? `${n} ${n === 1 ? 'item' : 'items'}` + (staat.zoek ? ` met "${staat.zoek}"` : '')
      + ' · Klik op een rij om te selecteren (Shift+klik: alles ertussen), of selecteer tekst en kopieer.' : 'Geen items (kijk bij de labels en het zoekveld).';
    const alles = document.createElement('button');
    alles.type = 'button'; alles.className = 'knop klein'; alles.textContent = 'Alles kopiëren';
    alles.title = 'Alle items in deze lijst kopiëren, elk op een eigen regel';
    alles.onclick = () => kopieer(items.slice().sort(opVolgorde));
    if (n) samen.append(alles);
    const oud = doos.querySelector('.lijstrol'), was = oud ? oud.scrollTop : 0;
    const rol = document.createElement('div');
    rol.className = 'lijstrol';
    rol.append(tabel);
    doos.replaceChildren(samen, rol);
    zetGekozen();
    if (!teken.gescrold) { // één keer (en na Vandaag) naar de week van vandaag of de eerstvolgende
      teken.gescrold = true;
      const ma = maandagVan(vandaag());
      const doel = [...rol.querySelectorAll('tbody[data-ma]')].find(x => x.dataset.ma >= ma);
      rol.scrollTop = doel ? doel.offsetTop - kop.offsetHeight : 0;
    } else rol.scrollTop = was;
  }

  function lijstRij(it, w) {
    const tr = document.createElement('tr');
    tr.className = 'lijstrij ' + it.soort + (it.nieuw ? ' nieuw' : '') + (it.wacht ? ' wacht' : '') + (it.weg ? ' weg' : '') + (it.let_op.length ? ' letop' : '');
    tr.dataset.id = it.id;
    const td = (tekst, cls) => { const x = document.createElement('td'); if (cls) x.className = cls; if (tekst) x.textContent = tekst; tr.append(x); return x; };
    const k = td('', 'k');
    if (!it.wacht) {
      lijstVolgorde.push(it.id);
      const c = document.createElement('input'); c.type = 'checkbox'; c.className = 'kies'; c.setAttribute('aria-label', 'Selecteren');
      c.onclick = e => { e.stopPropagation(); kiesRij(it.id, e.shiftKey, c.checked); };
      k.append(c);
    } else k.textContent = '◷';
    td(`wk ${w.nr} · ${kortP(w.periode || '')}`, 'weeknaam');
    td(wanneerTekst(it) || 'hele week', 'wanneer' + (it.heleWeek ? ' zacht' : ''));
    td(it.tijd || '', 'tijd');
    const tt = td('', 'titel');
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'lijst-titel'; b.append(...metZoekwoord(it.titel || it.origineel.replace(/\s+/g, ' ').trim()));
    b.title = it.origineel.trim() + (it.let_op.length ? '\nLet op: ' + it.let_op.join(', ') : '') + (it.wacht ? '\n(wacht op Excel)' : '');
    b.onclick = e => { e.stopPropagation(); toonDetails(it, b); };
    tt.append(b);
    const l = labelVan(it);
    td('', 'labelnaam').innerHTML = `<span class="bol ${l}"></span>`;
    tr.lastChild.append(LABELS[l].enkel);
    td(it.spook ? '' : it.bron.cel, 'celnaam');
    tr.onclick = e => {
      if (it.wacht || e.target.closest('button, input, a') || String(getSelection())) return;
      kiesRij(it.id, e.shiftKey);
    };
    return tr;
  }

  /* Shift = alles tussen de vorige keuze en deze krijgt dezelfde stand. */
  function kiesRij(id, shift, aan = !staat.selectie.has(id)) {
    const a = lijstVolgorde.indexOf(laatsteKeuze), b = lijstVolgorde.indexOf(id);
    if (shift && a >= 0 && b >= 0) {
      for (const x of lijstVolgorde.slice(Math.min(a, b), Math.max(a, b) + 1)) staat.selectie[aan ? 'add' : 'delete'](x);
      zetGekozen();
      if (shift) getSelection().removeAllRanges();
    } else kies(id, aan);
    laatsteKeuze = id;
  }

  /* ---------- checklist (tabblad 2) ----------
   * Elk punt met advies: staat het al in de planning (lib/checklist.js)? Een vinkje in Excel (pt.vink) telt als
   * afgewerkt; zelf (af)vinken = alleen op deze computer (chrome.storage.local.checklistKlaar, sleutel = de tekst van het
   * punt) en gaat voor, Excel verandert niet. ✓ naast een voorstel = "klopt": punt afgevinkt met dat item erbij, daarna
   * alleen dat item (groen). ✕ = "klopt niet": dat voorstel weg (checklistNee), het volgende schuift door; ↺ zet ze terug. Klik op een treffer = details; "In planning" opent het formulier met de tekst als titel. */
  const puntSleutel = pt => pt.tekst.toLowerCase();
  /* Afgewerkt? Eigen keuze op deze computer gaat voor, anders het vinkje in Excel (pt.vink). */
  function puntKlaar(pt) {
    const v = staat.klaar[puntSleutel(pt)];
    if (v === undefined) return { klaar: pt.vink === true, item: null };
    return { klaar: !!v, item: (v && v.item) || null };
  }
  async function zetKlaar(pt, klaar, item) {
    const k = puntSleutel(pt);
    if (!item && klaar === (pt.vink === true)) delete staat.klaar[k]; // zelfde als Excel: Excel volgen
    else staat.klaar[k] = klaar ? { datum: vandaag(), ...(item ? { item } : {}) } : false;
    await chrome.storage.local.set({ checklistKlaar: staat.klaar });
    teken();
  }
  const neeSleutel = it => it.origineel.trim().toLowerCase();
  async function zetNee(pt, item) {
    const k = puntSleutel(pt);
    if (item) staat.nee[k] = [...new Set([...(staat.nee[k] || []), neeSleutel(item)])]; else delete staat.nee[k];
    await chrome.storage.local.set({ checklistNee: staat.nee });
    teken();
  }
  function trefferKnop(item, score, p) {
    const b = document.createElement('button');
    b.type = 'button'; b.className = 'treffer' + (score >= 0.75 ? ' sterk' : '') + (item.nieuw ? ' nieuw' : '');
    const w = p.weken.find(x => x.id === item.week);
    b.textContent = `${wanneerTekst(item) || (w ? 'week ' + w.nr : '')} ${item.titel || item.origineel.trim()}`.trim();
    b.title = (score == null ? 'Bevestigd' : (score >= 0.75 ? 'Staat er waarschijnlijk al in' : 'Lijkt erop') + ` (${Math.round(score * 100)}%)`) + '\n' + item.origineel.trim();
    b.onclick = e => { e.stopPropagation(); toonDetails(item, b); };
    return b;
  }
  function tekenChecklist() {
    const doos = $('checklist'), p = staat.planning;
    doos.hidden = false;
    const punten = (p.checklist && p.checklist.punten) || [];
    const items = zichtbareItems().filter(it => !it.weg);
    const samen = document.createElement('div');
    samen.className = 'lijstsamen';
    const rol = document.createElement('div');
    rol.className = 'lijstrol';
    if (!punten.length) {
      samen.textContent = p.checklist ? 'Het blad "' + p.checklist.blad + '" is leeg.' : 'Er is geen blad "Checklist" in dit bestand.';
      doos.replaceChildren(samen);
      return;
    }
    const tabel = document.createElement('table');
    tabel.className = 'lijsttabel checklisttabel';
    tabel.innerHTML = '<thead><tr><th class="k" title="Afgewerkt">✓</th><th>Punt</th><th>Staat in de planning?</th><th class="celnaam">Cel</th></tr></thead>';
    const tb = document.createElement('tbody');
    let nKlaar = 0, nGevonden = 0, nTotaal = 0, nExcel = 0;
    for (const pt of punten) {
      if (pt.kop) {
        const tr = document.createElement('tr'); tr.className = 'periodekop';
        const th = document.createElement('th'); th.colSpan = 4; th.textContent = pt.tekst;
        tr.append(th); tb.append(tr); continue;
      }
      nTotaal++;
      if (pt.vink != null) nExcel++;
      const { klaar, item: bevestigd } = puntKlaar(pt);
      const nee = new Set(staat.nee[puntSleutel(pt)] || []);
      const treffers = Checklist.advies(pt, items, Infinity).filter(x => !nee.has(neeSleutel(x.item))).slice(0, 3);
      if (klaar) nKlaar++;
      if (treffers.length || bevestigd) nGevonden++;
      if (staat.zoek && !pt.tekst.toLowerCase().includes(staat.zoek)) continue;
      if (klaar && staat.verbergKlaar) continue;
      const tr = document.createElement('tr');
      tr.className = 'checkrij' + (klaar ? ' klaar' : '');
      const k = document.createElement('td'); k.className = 'k';
      const c = document.createElement('input'); c.type = 'checkbox'; c.checked = klaar; c.setAttribute('aria-label', 'Afgewerkt');
      c.title = pt.vink == null ? 'Afgewerkt (alleen op deze computer)'
        : (pt.vink ? 'Afgevinkt in Excel' : 'Niet afgevinkt in Excel') + ` (cel ${pt.vinkCel})` + (klaar !== pt.vink ? '; hier anders gezet' : '');
      c.onchange = () => zetKlaar(pt, c.checked);
      k.append(c);
      const t = document.createElement('td'); t.className = 'titel puntnaam'; t.textContent = pt.tekst; t.title = pt.tekst;
      const a = document.createElement('td'); a.className = 'advies';
      if (bevestigd) {
        // "klopt" gekozen: alleen dat item, groen met vinkje
        const it = p.items.find(x => x.id === bevestigd.id);
        const b = it ? trefferKnop(it, null, p) : document.createElement('span');
        if (!it) { b.className = 'treffer'; b.textContent = bevestigd.tekst; b.title = 'Dit item staat niet meer op dezelfde plek in de planning'; }
        b.classList.add('bevestigd');
        a.append(b);
      } else if (treffers.length) {
        for (const { item, score } of treffers) {
          const b = trefferKnop(item, score, p);
          const ja = document.createElement('button');
          ja.type = 'button'; ja.className = 'klopt'; ja.textContent = '✓';
          ja.title = 'Klopt: dit is het, punt afvinken';
          ja.setAttribute('aria-label', 'Klopt, afvinken: ' + b.textContent);
          ja.onclick = e => { e.stopPropagation(); zetKlaar(pt, true, { id: item.id, tekst: b.textContent }); };
          const weg = document.createElement('button');
          weg.type = 'button'; weg.className = 'kloptniet'; weg.textContent = '✕';
          weg.title = 'Klopt niet: ander voorstel tonen';
          weg.setAttribute('aria-label', 'Klopt niet: ' + b.textContent);
          weg.onclick = e => { e.stopPropagation(); zetNee(pt, item); };
          const paar = document.createElement('span'); paar.className = 'trefferpaar';
          paar.append(b, ja, weg);
          a.append(paar);
        }
      } else {
        const n = document.createElement('span'); n.className = 'zacht'; n.textContent = nee.size ? 'geen andere voorstellen' : 'niet gevonden';
        const plusB = document.createElement('button');
        plusB.type = 'button'; plusB.className = 'knop klein'; plusB.textContent = '+ In planning';
        plusB.title = 'Nieuw item met deze tekst als titel';
        plusB.onclick = () => openFormulier(null, { datum: vandaag(), titel: pt.hoofd || pt.tekst });
        a.append(n, plusB);
      }
      if (!bevestigd && nee.size) {
        const terug = document.createElement('button');
        terug.type = 'button'; terug.className = 'neeterug'; terug.textContent = `↺ ${nee.size} afgewezen`;
        terug.title = 'Afgewezen voorstellen weer tonen';
        terug.onclick = e => { e.stopPropagation(); zetNee(pt, null); };
        a.append(terug);
      }
      const cel = document.createElement('td'); cel.className = 'celnaam'; cel.textContent = pt.cel;
      if (pt.vink != null) {
        const e = document.createElement('span'); e.className = 'excelvink' + (pt.vink ? ' aan' : '');
        e.textContent = pt.vink ? '✓ Excel' : '☐ Excel'; e.title = (pt.vink ? 'Afgevinkt' : 'Niet afgevinkt') + ' in Excel, cel ' + pt.vinkCel;
        cel.append(' ', e);
      }
      tr.append(k, t, a, cel);
      tb.append(tr);
    }
    tabel.append(tb);
    rol.append(tabel);
    samen.textContent = `${nTotaal} punten · ${nKlaar} afgewerkt · ${nGevonden} gevonden in de planning. ` + (nExcel ? 'Vinkjes uit Excel tellen mee; zelf (af)vinken' : 'Afvinken') + ' blijft op deze computer, Excel verandert niet. Bij een voorstel: ✓ = klopt, afvinken; ✕ = klopt niet, ander voorstel.';
    const v = document.createElement('label'); v.className = 'vink';
    const vc = document.createElement('input'); vc.type = 'checkbox'; vc.checked = staat.verbergKlaar;
    vc.onchange = () => { staat.verbergKlaar = vc.checked; chrome.storage.local.set({ checklistVerberg: vc.checked }); teken(); };
    v.append(vc, ' Afgewerkte verbergen');
    samen.append(v);
    const oud = doos.querySelector('.lijstrol'), was = oud ? oud.scrollTop : 0;
    doos.replaceChildren(samen, rol);
    rol.scrollTop = was;
  }

  /* ---------- details ---------- */
  function toonDetails(it, knop) {
    const d = $('details');
    d.replaceChildren();
    const sluit = document.createElement('button');
    sluit.className = 'knop icoon sluit'; sluit.setAttribute('aria-label', 'Sluiten'); sluit.innerHTML = '<svg viewBox="0 0 20 20"><path d="M5 5l10 10M15 5 5 15"/></svg>';
    sluit.onclick = sluitDetails;
    const h = document.createElement('h3');
    h.textContent = it.titel || it.origineel.trim();
    if (it.nieuw) h.className = 'nieuw';
    d.append(sluit, h);
    if (it.nieuw || it.let_op.length || it.wacht) {
      const p = document.createElement('div');
      if (it.wacht) p.insertAdjacentHTML('beforeend', `<span class="label wacht">${it.weg ? 'wordt weggehaald' : 'wacht op Excel'}</span>`);
      if (it.nieuw) p.insertAdjacentHTML('beforeend', '<span class="label nieuw">nieuw</span>');
      for (const l of it.let_op) { const s = document.createElement('span'); s.className = 'label letop'; s.textContent = l; p.append(s); }
      d.append(p);
    }
    const w = staat.planning.weken.find(x => x.id === it.week);
    const dl = document.createElement('dl');
    const rij = (k, v) => { if (!v) return; const dt = document.createElement('dt'); dt.textContent = k; const dd = document.createElement('dd'); dd.textContent = v; dl.append(dt, dd); };
    rij('Wanneer', it.heleWeek ? 'Hele week ' + (w ? w.nr : '') : it.datums.map(x => DAG_LANG.format(alsDatum(x))).join(', '));
    rij('Tijd', it.tijd);
    rij('Label', LABELS[labelVan(it)].enkel + (it.soort === 'overleg' ? ' (overlegrij)' : ''));
    rij('Week', w ? `Week ${w.nr} · ${kortP(w.periode)}${w.lesweek ? ' · ' + w.lesweek : ''}` : '');
    if (!it.spook) rij('In Excel', `Cel ${it.bron.cel}, regel ${it.bron.regels.map(r => r + 1).join(' en ')}`);
    d.append(dl);
    const pre = document.createElement('pre'); pre.textContent = it.origineel; d.append(pre);

    const knoppen = document.createElement('div');
    knoppen.className = 'detailknoppen';
    if (!it.wacht) {
      const bewerk = document.createElement('button');
      bewerk.type = 'button'; bewerk.className = 'knop hoofd'; bewerk.textContent = 'Bewerken';
      bewerk.onclick = () => { sluitDetails(); openFormulier(it); };
      const kleur = document.createElement('button');
      kleur.type = 'button'; kleur.className = 'knop'; kleur.textContent = it.nieuw ? 'Maak zwart' : 'Maak rood';
      kleur.title = it.nieuw ? 'Niet meer nieuw: de regel wordt zwart in Excel' : 'Markeer als nieuw: de regel wordt rood in Excel';
      kleur.onclick = () => zetInRij({ soort: 'kleur', item: kaal(it), rood: !it.nieuw, omschrijving: `${titelVan(it)} ${it.nieuw ? 'zwart' : 'rood'} gemaakt` });
      const sel = document.createElement('button');
      sel.type = 'button'; sel.className = 'knop'; sel.textContent = staat.selectie.has(it.id) ? 'Deselecteren' : 'Selecteren';
      sel.title = 'Meerdere items tegelijk zwart maken, verwijderen of kopiëren (ook met Ctrl+klik op een item)';
      sel.onclick = () => { sluitDetails(); kies(it.id); };
      knoppen.append(bewerk, kleur, sel);
    }
    const a = document.createElement('a');
    a.className = 'knop'; a.textContent = it.spook ? 'Open in Excel' : 'Open cel in Excel';
    a.href = naarExcel(Bron.excelLink(staat.bron, staat.planning.blad, it.spook ? null : it.bron.cel));
    knoppen.append(a);
    d.append(knoppen);

    d.hidden = false;
    const r = knop.getBoundingClientRect(), bw = d.offsetWidth, bh = d.offsetHeight;
    let x = r.right + 8, y = r.top;
    if (x + bw > innerWidth - 10) x = Math.max(10, r.left - bw - 8);
    if (y + bh > innerHeight - 10) y = Math.max(10, innerHeight - bh - 10);
    d.style.left = x + 'px'; d.style.top = y + 'px';
    sluit.focus();
  }
  function sluitDetails() { $('details').hidden = true; }

  /* ---------- formulier (nieuw / bewerken) ---------- */
  function koppelFormulier() {
    const f = $('bewerkForm');
    for (const el of f.elements) el.addEventListener('input', voorbeeld);
    $('fHeleWeek').addEventListener('change', () => { zetHeleWeek(); voorbeeld(); });
    $('fAnnuleer').onclick = () => $('bewerkDialoog').close();
    $('fVerwijder').onclick = () => {
      const it = staat.bewerk;
      if (!it || !confirm(`${titelVan(it)} weghalen uit de jaarplanning?`)) return;
      $('bewerkDialoog').close();
      zetInRij({ soort: 'verwijderen', item: kaal(it), omschrijving: `${titelVan(it)} weggehaald` });
    };
    f.onsubmit = e => {
      e.preventDefault();
      const v = leesFormulier();
      try { Bewerk.regelTekst(v); } catch (err) { fout(err.message); return; }
      if (!v.heleWeek && !weekVan(v.datum)) { fout('Die datum valt niet in een week van de planning.'); return; }
      if (!v.heleWeek && v.tot && v.tot < v.datum) { fout('De einddatum ligt voor de begindatum.'); return; }
      if (!v.heleWeek && v.tot && maandagVan(v.tot) !== maandagVan(v.datum)) { fout('Een item over meer dagen moet binnen één week vallen (zo staat het ook in Excel).'); return; }
      $('bewerkDialoog').close();
      const it = staat.bewerk;
      const titel = '"' + v.titel.slice(0, 40) + '"';
      if (it) zetInRij({ soort: 'wijzigen', item: kaal(it), v, omschrijving: `${titel} gewijzigd` });
      else zetInRij({ soort: 'toevoegen', v, omschrijving: `${titel} toegevoegd` });
    };
  }

  const weekVan = datum => datum && staat.planning.weken.find(w => w.maandag === maandagVan(datum));

  function openFormulier(item, start = {}) {
    if (!staat.planning) return;
    staat.bewerk = item;
    const v = item ? Bewerk.waardenVan(item) : { titel: start.titel || '', datum: start.datum || vandaag(), tot: null, tijd: '', soort: 'activiteit', heleWeek: !!start.heleWeek, week: start.week || null, rood: true };
    if (item) v.rood = true; // gewijzigd = rood (afspraak); uitvinken mag
    $('fKop').textContent = item ? 'Item bewerken' : 'Nieuw item';
    $('fTitel').value = v.titel;
    $('fSoort').value = v.soort;
    $('fHeleWeek').checked = !!v.heleWeek;
    $('fDatum').value = v.heleWeek ? (v.week || v.datum || '') : (v.datum || '');
    $('fTot').value = v.tot || '';
    $('fTijd').value = v.tijd || '';
    $('fRood').checked = v.rood;
    $('fVerwijder').hidden = !item;
    $('fVerspreid').hidden = !(item && v.verspreid);
    zetHeleWeek();
    fout(null);
    voorbeeld();
    $('bewerkDialoog').showModal();
    $('fTitel').focus();
  }

  function zetHeleWeek() {
    const hw = $('fHeleWeek').checked;
    $('fDatumLabel').textContent = hw ? 'Week van' : 'Datum';
    $('fTotVeld').hidden = hw;
    $('fTijdVeld').hidden = false;
  }

  function leesFormulier() {
    const heleWeek = $('fHeleWeek').checked;
    const datum = $('fDatum').value || null;
    const w = weekVan(datum);
    return {
      titel: $('fTitel').value, soort: $('fSoort').value, heleWeek,
      datum, tot: heleWeek ? null : ($('fTot').value || null), tijd: $('fTijd').value.trim(),
      week: heleWeek ? (w ? w.id : null) : null, rood: $('fRood').checked,
    };
  }

  function voorbeeld() {
    const v = leesFormulier();
    const el = $('fVoorbeeld');
    try {
      const tekst = Bewerk.regelTekst(v);
      const w = weekVan(v.datum);
      el.textContent = tekst;
      el.className = 'voorbeeld' + (v.rood ? ' nieuw' : '');
      $('fWaar').textContent = w ? `Komt in week ${w.nr} (${kortP(w.periode)}), cel ${v.soort === 'overleg' ? w.cellen.overleg : w.cellen.activiteiten}` : 'Deze datum valt niet in de planning.';
    } catch (e) {
      el.textContent = '…'; el.className = 'voorbeeld';
      $('fWaar').textContent = '';
    }
  }

  function fout(tekst) {
    $('fFout').hidden = !tekst;
    $('fFout').textContent = tekst || '';
  }

  /* ---------- instellingen ---------- */
  function openInstellingen() {
    $('link').value = staat.bron ? staat.bron.link : '';
    $('linkFout').hidden = true;
    if (!$('instellingen').open) $('instellingen').showModal();
  }

  async function slaInstellingenOp(e) {
    const bron = Bron.leesLink($('link').value.trim());
    if (!bron) {
      e.preventDefault();
      $('linkFout').textContent = 'Dit is geen link naar een Excel-bestand op SharePoint. Gebruik het adres uit de adresbalk als het bestand open staat in Excel Online.';
      $('linkFout').hidden = false;
      return;
    }
    const link = Bron.excelLink(bron); // opgeschoond: zonder share-code en andere parameters
    const anders = !staat.bron || staat.bron.link !== link;
    staat.bron = { link, ...bron };
    await chrome.storage.local.set({ bron: { link } });
    if (anders) {
      staat.planning = null; staat.tijd = 0; staat.wachtrij = []; staat.laatste = null;
      await bewaarWachtrij();
      teken(); await vernieuw();
    }
  }

  /* ---------- hulpjes ---------- */
  function push(map, k, v) { const a = map.get(k); if (a) a.push(v); else map.set(k, [v]); }
  function meestVoorkomend(lijst) {
    const n = new Map(); let beste = null, max = 0;
    for (const x of lijst) { const c = (n.get(x) || 0) + 1; n.set(x, c); if (c > max) { max = c; beste = x; } }
    return beste;
  }
  const zacht = hex => `color-mix(in srgb, #${hex} 45%, white)`;

  /* Voor bijwerken.js: niet herladen terwijl er iets naar Excel gaat. */
  globalThis.Kalender = { bezig: () => staat.bezig };

  start();
})();
