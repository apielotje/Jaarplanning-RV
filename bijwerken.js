/* Bijwerken vanaf GitHub, in de instellingen van de kalender (zelfde werkwijze als Simulise-RV).
 *
 * De extensie schrijft de nieuwe bestanden van GitHub in zijn eigen map en herlaadt. De extensiemap (map.js) kies je
 * hier één keer; Chrome vraagt bij het bijwerken soms opnieuw om toestemming, dat is één klik.
 *
 * Eén knop doet eerst controleren; pas als er een hogere versie is, wordt die "Bijwerken naar <versie>". Daarnaast
 * "Geforceerd": altijd, ook zonder nieuw versienummer. Tak is altijd main.
 *
 * Werkwijze: laatste commit van main opvragen, de lijst met bestanden (git tree) ophalen (twee vragen aan de API),
 * per bestand de git-hash van het bestand op schijf vergelijken en alleen wat anders is downloaden (van
 * raw.githubusercontent.com, bij die commit). Pas als alles binnen is wordt er geschreven, manifest.json als laatste,
 * zodat een afgebroken download niets half achterlaat. Er wordt niets verwijderd.
 *
 * Herladen sluit het kalendertabblad; background.js opent het daarna opnieuw (`heropenKalender`). Niet bijwerken
 * terwijl er iets naar Excel wordt opgeslagen; de wachtrij zelf staat in chrome.storage en gaat na het herladen door.
 */
(() => {
  const $ = (id) => document.getElementById(id);
  const huidig = chrome.runtime.getManifest();
  let map = null;

  /* ---------- Bestanden ---------- */
  async function bestand(dir, pad, maken = false) {
    const delen = pad.split('/');
    const naam = delen.pop();
    let d = dir;
    for (const deel of delen) d = await d.getDirectoryHandle(deel, { create: maken });
    return d.getFileHandle(naam, { create: maken });
  }

  async function schrijf(dir, pad, data) {
    const w = await (await bestand(dir, pad, true)).createWritable();
    await w.write(data);
    await w.close();
  }

  /* Git-hash van een bestand op schijf (sha1 van "blob <lengte>\0<inhoud>"), of null als het er niet is. */
  async function gitHash(dir, pad) {
    let data;
    try { data = new Uint8Array(await (await (await bestand(dir, pad)).getFile()).arrayBuffer()); }
    catch { return null; }
    const kop = new TextEncoder().encode(`blob ${data.length}\0`);
    const alles = new Uint8Array(kop.length + data.length);
    alles.set(kop); alles.set(data, kop.length);
    const h = new Uint8Array(await crypto.subtle.digest('SHA-1', alles));
    return [...h].map((b) => b.toString(16).padStart(2, '0')).join('');
  }

  /* ---------- Bijwerken ---------- */
  async function bijwerken(geforceerd = false) {
    if (!map) throw new Error('Kies eerst de extensiemap (Instellen).');
    if (globalThis.Kalender?.bezig()) throw new Error('Er wordt net iets opgeslagen in Excel. Probeer het zo opnieuw.');
    if (!(await ExtMap.toestemming(map))) throw new Error('Geen toestemming om in de extensiemap te schrijven.');
    await ExtMap.controleer(map);

    if (!geforceerd) {
      const { update } = await chrome.storage.local.get('update');
      if (!update?.beschikbaar) { melding(`Je hebt al de nieuwste versie (${huidig.version}).`); return; }
    }
    const tak = GH.TAK;
    melding(`Laatste versie van ${tak} opvragen…`);
    const sha = (await (await GH.api(`/commits/${encodeURIComponent(tak)}`, 'application/vnd.github.sha')).text()).trim();
    const boom = await (await GH.api(`/git/trees/${sha}?recursive=1`)).json();
    if (boom.truncated) throw new Error('De repo is te groot om zo bij te werken.');
    const lijst = boom.tree.filter((x) => x.type === 'blob' && !x.path.split('/').some((d) => d === '..' || d === ''));

    const nieuw = [];
    for (const [n, b] of lijst.entries()) {
      melding(`Vergelijken en ophalen: ${n + 1} van ${lijst.length}`);
      if ((await gitHash(map, b.path)) === b.sha) continue;   // al gelijk
      const data = new Uint8Array(await (await GH.raw(sha, b.path)).arrayBuffer());
      nieuw.push({ pad: b.path, data });
    }
    if (!nieuw.length) melding('Alle bestanden zijn al gelijk aan GitHub.');

    const m = nieuw.find((f) => f.pad === 'manifest.json');
    if (m && JSON.parse(new TextDecoder().decode(m.data)).name !== huidig.name) throw new Error('Het manifest op GitHub hoort bij een andere extensie; niets gewijzigd.');
    nieuw.sort((a, b) => (a.pad === 'manifest.json') - (b.pad === 'manifest.json'));   // manifest als laatste
    for (const [n, f] of nieuw.entries()) {
      melding(`Schrijven: ${n + 1} van ${nieuw.length}`);
      await schrijf(map, f.pad, f.data);
    }
    melding(`${nieuw.length} bestand(en) bijgewerkt vanaf ${tak} (${sha.slice(0, 7)}). De extensie herlaadt; de kalender gaat zo weer open…`);
    await chrome.storage.local.set({ bijgewerkt: { tijd: Date.now(), bestanden: nieuw.length, tak, commit: sha }, heropenKalender: location.search || '' });
    setTimeout(() => Bijwerken.herlaad(), 1500);
  }

  /* ---------- Scherm ---------- */
  function melding(t, fout = false) {
    $('bw-melding').textContent = t;
    $('bw-melding').classList.toggle('fout', fout);
  }

  async function toon() {
    map = (await ExtMap.lees()) || null;
    const { update, bijgewerkt } = await chrome.storage.local.get(['update', 'bijgewerkt']);
    const s = $('bw-status');
    if (!update) s.textContent = `Versie ${huidig.version}`;
    else if (update.fout) s.textContent = `Versie ${huidig.version} · controleren mislukt`;
    else if (update.beschikbaar) s.textContent = `Versie ${update.laatste} staat klaar (je hebt ${huidig.version})`;
    else s.textContent = `Nieuwste versie (${huidig.version})`;
    $('bw-doe').textContent = update?.beschikbaar ? `Bijwerken naar ${update.laatste}` : 'Controleren';
    $('bw-doe').classList.toggle('hoofd', !!update?.beschikbaar);
    $('instellingenKnop').classList.toggle('update', !!update?.beschikbaar);
    $('instellingenKnop').title = update?.beschikbaar ? `Instellingen · versie ${update.laatste} staat klaar` : 'Instellingen';
    $('bw-laatst').textContent = bijgewerkt?.commit ? `Laatst bijgewerkt: ${bijgewerkt.tak} ${bijgewerkt.commit.slice(0, 7)}, ${new Date(bijgewerkt.tijd).toLocaleString('nl-NL', { dateStyle: 'short', timeStyle: 'short' })}.` : '';
    $('bw-map').textContent = map ? `Extensiemap: ${map.name}` : 'Nog geen extensiemap gekozen: de map met manifest.json die je in chrome://extensions hebt geladen.';
    $('bw-kies').textContent = map ? 'Andere map' : 'Map kiezen';
    $('bw-vergeet').hidden = !map;
    if (!map) $('bw-instellen').open = true;
  }

  const knop = (id, f) => $(id).addEventListener('click', async () => {
    const knoppen = ['bw-doe', 'bw-forceer'].map((k) => $(k));
    knoppen.forEach((b) => { b.disabled = true; });
    try { await f(); } catch (e) { melding(e.message, true); }
    knoppen.forEach((b) => { b.disabled = false; });
    toon();
  });

  knop('bw-doe', async () => {
    const { update } = await chrome.storage.local.get('update');
    if (update?.beschikbaar) { await bijwerken(false); return; }
    melding('Controleren…');
    const s = await GH.controleer();
    if (s.fout) throw new Error(s.fout);
    melding(s.beschikbaar ? `Versie ${s.laatste} staat klaar.` : `Je hebt de nieuwste versie (${huidig.version}).`);
  });
  knop('bw-forceer', () => bijwerken(true));
  knop('bw-kies', async () => {
    const dir = await ExtMap.kies();
    if (!dir) return;
    map = dir;
    melding('Map onthouden.');
  });
  knop('bw-vergeet', async () => { await ExtMap.vergeet(); map = null; melding('Map vergeten.'); });
  chrome.storage.onChanged.addListener((wat, gebied) => { if (gebied === 'local' && ('update' in wat || 'bijgewerkt' in wat)) toon(); });

  /* Voor de test (tools/test.js): een map instellen zonder kiesvenster, en herladen vervangen. */
  globalThis.Bijwerken = {
    herlaad: () => chrome.runtime.reload(),
    async zetMap(dir) { await ExtMap.bewaar(dir); map = dir; await toon(); },
  };

  toon();
})();
