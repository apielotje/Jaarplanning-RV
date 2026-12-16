/* Maandkalender van de jaarplanning. Alleen lezen (versie 1).
 *
 * Opslag:
 *  - chrome.storage.local `bron`  { link }           : link naar het Excel-bestand, opgeschoond (alleen site + bestands-ID,
 *                                                     geen share-code) en alleen op deze computer (niet gesynct)
 *  - chrome.storage.local `cache` { tijd, meta, data } : laatst opgehaalde planning, zodat de kalender meteen iets toont
 *  - chrome.storage.local `weergave` { overleg, alleenNieuw }
 * Namen uit de planning blijven op deze computer; er gaat niets naar een andere plek dan SharePoint.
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

  const staat = {
    bron: null,          // { link, site, id | pad }
    planning: null,      // { blad, weken, items, periodes, problemen }
    meta: null,
    tijd: 0,
    maand: null,         // 'jjjj-mm-01'
    overleg: true,
    alleenNieuw: false,
    zoek: '',
    bezig: false,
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

  /* ---------- opstarten ---------- */
  async function start() {
    const { bron, cache, weergave } = await chrome.storage.local.get(['bron', 'cache', 'weergave']);
    if (weergave) { staat.overleg = weergave.overleg !== false; staat.alleenNieuw = !!weergave.alleenNieuw; }
    $('toonOverleg').checked = staat.overleg;
    $('alleenNieuw').checked = staat.alleenNieuw;
    staat.maand = maandUitAdres() || maandStart(vandaag());
    koppel();

    if (bron && bron.link) staat.bron = { link: bron.link, ...Bron.leesLink(bron.link) };
    if (cache && cache.data && staat.bron && cache.link === staat.bron.link) {
      staat.planning = cache.data; staat.meta = cache.meta; staat.tijd = cache.tijd;
    }
    teken();
    if (!staat.bron) openInstellingen();
    else vernieuw();
  }

  function maandUitAdres() {
    const m = /[?&]maand=(\d{4}-\d{2})/.exec(location.search);
    return m ? m[1] + '-01' : null;
  }

  function koppel() {
    $('vorige').onclick = () => naarMaand(volgendeMaand(staat.maand, -1));
    $('volgende').onclick = () => naarMaand(volgendeMaand(staat.maand, 1));
    $('vandaag').onclick = () => naarMaand(maandStart(vandaag()));
    $('vernieuw').onclick = () => vernieuw();
    $('instellingenKnop').onclick = openInstellingen;
    $('toonOverleg').onchange = e => { staat.overleg = e.target.checked; bewaarWeergave(); teken(); };
    $('alleenNieuw').onchange = e => { staat.alleenNieuw = e.target.checked; bewaarWeergave(); teken(); };
    $('zoek').oninput = e => { staat.zoek = e.target.value.trim().toLowerCase(); teken(); };
    $('annuleer').onclick = () => $('instellingen').close();
    $('instellingenForm').onsubmit = slaInstellingenOp;
    document.addEventListener('keydown', e => {
      // niet tijdens typen (zoeken, instellingen); wel na een klik op een vinkje
      if (e.target.closest('input[type=search], input[type=url], input[type=text], dialog, textarea') || e.ctrlKey || e.metaKey || e.altKey) return;
      if (e.key === 'ArrowLeft') $('vorige').click();
      else if (e.key === 'ArrowRight') $('volgende').click();
      else if (e.key === 't' || e.key === 'T') $('vandaag').click();
      else if (e.key === 'Escape') sluitDetails();
    });
    document.addEventListener('click', e => {
      if (!$('details').hidden && !e.target.closest('#details, .item')) sluitDetails();
    });
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible' && staat.bron && Date.now() - staat.tijd > VERVERS_NA) vernieuw();
    });
    window.addEventListener('resize', sluitDetails);
  }

  function naarMaand(m) {
    staat.maand = m;
    history.replaceState(null, '', '?maand=' + m.slice(0, 7));
    sluitDetails();
    teken();
  }

  function bewaarWeergave() {
    chrome.storage.local.set({ weergave: { overleg: staat.overleg, alleenNieuw: staat.alleenNieuw } });
  }

  /* ---------- ophalen ---------- */
  async function vernieuw() {
    if (!staat.bron || staat.bezig) return;
    staat.bezig = true;
    $('vernieuw').classList.add('draait');
    zetStatus('Ophalen…');
    try {
      const { buffer, meta } = await Bron.haal(staat.bron);
      const planning = await Planning.leesBestand(buffer);
      staat.planning = planning; staat.meta = meta; staat.tijd = Date.now();
      await chrome.storage.local.set({ cache: { link: staat.bron.link, tijd: staat.tijd, meta, data: planning } });
      melding(null);
      teken();
    } catch (e) {
      const code = e.code || (e.message === 'GEEN_PLANNING' ? 'GEEN_PLANNING' : /ZIP/.test(e.message) ? 'BESTAND' : 'ONBEKEND');
      const tekst = {
        GEEN_PLANNING: 'In dit bestand staan geen rijen met "week NN". Is dit de jaarplanning?',
        BESTAND: 'Het bestand kon niet gelezen worden als Excel-bestand.',
        ONBEKEND: 'Er ging iets mis bij het lezen van de planning.',
      }[code] || e.message;
      melding(tekst + (staat.planning ? ' Je ziet de versie van ' + wanneer(staat.tijd) + '.' : ''), 'fout', code,
        code === 'INLOG' ? { tekst: 'Open SharePoint', href: Bron.excelLink(staat.bron) } : null);
      console.error('[Jaarplanning RV]', code, e);
    } finally {
      staat.bezig = false;
      $('vernieuw').classList.remove('draait');
      zetStatus();
    }
  }

  function wanneer(t) {
    if (!t) return '';
    const d = new Date(t), nu = new Date();
    return d.toDateString() === nu.toDateString() ? 'vandaag ' + TIJD.format(d) : DAG_KORT.format(d) + ' ' + TIJD.format(d);
  }

  function zetStatus(tekst) {
    const s = $('status');
    if (tekst) { s.textContent = tekst; return; }
    if (!staat.tijd) { s.textContent = ''; return; }
    s.textContent = 'Opgehaald ' + wanneer(staat.tijd);
    const gewijzigd = staat.meta && staat.meta.TimeLastModified ? new Date(staat.meta.TimeLastModified) : null;
    s.title = gewijzigd ? 'Excel laatst gewijzigd: ' + DAG_KORT.format(gewijzigd) + ' ' + TIJD.format(gewijzigd) : '';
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

  /* ---------- tekenen ---------- */
  function teken() {
    const eerste = staat.maand;
    $('maand').textContent = MAAND.format(alsDatum(eerste));
    $('openExcel').href = staat.bron ? Bron.excelLink(staat.bron) : '#';
    $('openExcel').setAttribute('aria-disabled', String(!staat.bron));
    zetStatus();

    const raster = $('raster'), leeg = $('leeg');
    raster.replaceChildren();
    if (!staat.planning) {
      raster.hidden = true; leeg.hidden = false;
      leeg.innerHTML = staat.bron
        ? '<h2>Planning ophalen…</h2><p>Even geduld.</p>'
        : '<h2>Nog geen planning gekoppeld</h2><p>Plak de link naar het Excel-bestand in de instellingen.</p>';
      return;
    }
    raster.hidden = false; leeg.hidden = true;

    const p = staat.planning;
    const weekOp = new Map(p.weken.map(w => [w.maandag, w]));
    const standaardKleur = meestVoorkomend(p.weken.map(w => w.kleur).filter(Boolean));
    const opDag = new Map(), heleWeek = new Map();
    for (const it of p.items) {
      if (it.soort === 'overleg' && !staat.overleg) continue;
      if (staat.alleenNieuw && !it.nieuw) continue;
      if (it.heleWeek) { push(heleWeek, it.week, it); continue; }
      for (const d of it.datums) push(opDag, d, it);
    }

    for (const kop of ['Week', ...DAGNAMEN]) {
      const k = document.createElement('div');
      k.className = 'dagkop'; k.textContent = kop; k.setAttribute('role', 'columnheader');
      raster.append(k);
    }

    const laatste = plus(volgendeMaand(eerste, 1), -1);
    const nu = vandaag();
    let rijen = 0;
    for (let ma = maandagVan(eerste); ma <= laatste; ma = plus(ma, 7)) {
      rijen++;
      const w = weekOp.get(ma);
      const bijzonder = w && w.kleur && w.kleur !== standaardKleur;
      raster.append(weekCel(w, ma, heleWeek.get(ma) || []));
      for (let i = 0; i < 7; i++) {
        const d = plus(ma, i);
        const cel = document.createElement('div');
        cel.className = 'cel dag' + (d.slice(0, 7) !== eerste.slice(0, 7) ? ' buiten' : '') + (i >= 5 ? ' weekend' : '') + (d === nu ? ' vandaag' : '');
        cel.setAttribute('role', 'gridcell');
        if (bijzonder) cel.style.setProperty('--dagkleur', zacht(w.kleur));
        const nr = document.createElement('span');
        nr.className = 'dagnr'; nr.textContent = String(+d.slice(8));
        nr.title = DAG_LANG.format(alsDatum(d));
        cel.append(nr, lijst(sorteer(opDag.get(d) || [])));
        raster.append(cel);
      }
    }
    raster.style.gridTemplateRows = `auto repeat(${rijen}, minmax(110px, 1fr))`;
  }

  function weekCel(w, ma, items) {
    const cel = document.createElement('div');
    cel.className = 'cel week';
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
    const per = document.createElement('small'); per.textContent = w.periode;
    nr.append(per);
    cel.append(nr);
    if (w.lesweek) { const l = document.createElement('div'); l.className = 'lesweek'; l.textContent = w.lesweek; cel.append(l); }
    if (w.thema) {
      const t = document.createElement('div');
      t.className = 'thema';
      for (const s of (w.themaStukken && w.themaStukken.length ? w.themaStukken : [{ t: w.thema, nieuw: w.themaNieuw }])) {
        const span = document.createElement('span');
        span.textContent = s.t;
        if (s.nieuw) span.className = 'nieuw';
        t.append(span);
      }
      cel.append(t);
    }
    cel.append(lijst(items));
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
    b.className = 'item ' + it.soort + (it.nieuw ? ' nieuw' : '') + (it.heleWeek ? ' heleweek' : '') + (it.let_op.length ? ' letop' : '');
    const titel = it.titel || it.origineel.trim();
    if (staat.zoek && (titel + ' ' + it.origineel).toLowerCase().includes(staat.zoek)) b.classList.add('treffer');
    if (it.tijd) { const t = document.createElement('span'); t.className = 'tijd'; t.textContent = it.tijd; b.append(t); }
    b.append(titel);
    b.title = it.origineel.trim() + (it.nieuw ? '\n(nieuw)' : '') + (it.let_op.length ? '\nLet op: ' + it.let_op.join(', ') : '');
    b.onclick = e => { e.stopPropagation(); toonDetails(it, b); };
    return b;
  }

  function sorteer(items) {
    return items.slice().sort((a, b) => (a.soort === b.soort ? 0 : a.soort === 'overleg' ? 1 : -1) || (a.tijd || '99').localeCompare(b.tijd || '99', 'nl', { numeric: true }));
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
    if (it.nieuw || it.let_op.length) {
      const p = document.createElement('div');
      if (it.nieuw) p.insertAdjacentHTML('beforeend', '<span class="label nieuw">nieuw</span>');
      for (const l of it.let_op) { const s = document.createElement('span'); s.className = 'label letop'; s.textContent = l; p.append(s); }
      d.append(p);
    }
    const w = staat.planning.weken.find(x => x.id === it.week);
    const dl = document.createElement('dl');
    const rij = (k, v) => { if (!v) return; const dt = document.createElement('dt'); dt.textContent = k; const dd = document.createElement('dd'); dd.textContent = v; dl.append(dt, dd); };
    rij('Wanneer', it.heleWeek ? 'Hele week ' + (w ? w.nr : '') : it.datums.map(x => DAG_LANG.format(alsDatum(x))).join(', '));
    rij('Tijd', it.tijd);
    rij('Soort', it.soort === 'overleg' ? 'Vast overleg' : 'Activiteit');
    rij('Week', w ? `Week ${w.nr} · ${w.periode}${w.lesweek ? ' · ' + w.lesweek : ''}` : '');
    rij('In Excel', `Cel ${it.bron.cel}, regel ${it.bron.regels.map(r => r + 1).join(' en ')}`);
    d.append(dl);
    const pre = document.createElement('pre'); pre.textContent = it.origineel; d.append(pre);
    const a = document.createElement('a');
    a.className = 'knop'; a.target = '_blank'; a.rel = 'noopener'; a.textContent = 'Open deze cel in Excel';
    a.href = Bron.excelLink(staat.bron, staat.planning.blad, it.bron.cel);
    d.append(a);

    d.hidden = false;
    const r = knop.getBoundingClientRect(), bw = d.offsetWidth, bh = d.offsetHeight;
    let x = r.right + 8, y = r.top;
    if (x + bw > innerWidth - 10) x = Math.max(10, r.left - bw - 8);
    if (y + bh > innerHeight - 10) y = Math.max(10, innerHeight - bh - 10);
    d.style.left = x + 'px'; d.style.top = y + 'px';
    sluit.focus();
  }
  function sluitDetails() { $('details').hidden = true; }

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
    if (anders) { staat.planning = null; staat.tijd = 0; teken(); vernieuw(); }
  }

  /* ---------- hulpjes ---------- */
  function push(map, k, v) { const a = map.get(k); if (a) a.push(v); else map.set(k, [v]); }
  function meestVoorkomend(lijst) {
    const n = new Map(); let beste = null, max = 0;
    for (const x of lijst) { const c = (n.get(x) || 0) + 1; n.set(x, c); if (c > max) { max = c; beste = x; } }
    return beste;
  }
  const zacht = hex => `color-mix(in srgb, #${hex} 45%, white)`;

  start();
})();
