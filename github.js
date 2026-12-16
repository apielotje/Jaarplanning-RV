/* Bijwerken vanaf GitHub: gedeeld door background.js (controleren, badge) en kalender.html (bijwerken, in de instellingen).
 * De repo is openbaar: er is geen token nodig. Zonder token mag elk internetadres maar 60 vragen per uur aan de
 * GitHub-API stellen, en op school delen collega's vaak één adres. Daarom komen het versienummer en de bestanden
 * van raw.githubusercontent.com (geen grens); de API alleen bij bijwerken, voor de commit en de lijst met bestanden.
 * Er gaat niets uit de planning naar GitHub: alleen het ophalen van de eigen bestanden.
 */
globalThis.GH = {
  REPO: 'apielotje/Jaarplanning-RV',
  TAK: 'main',

  async haal(url, accept) {
    let r;
    try { r = await fetch(url, { headers: accept ? { Accept: accept } : {}, cache: 'no-store' }); }
    catch { throw new Error('GitHub is niet bereikbaar (geen internet?)'); }
    if (r.status === 404) throw new Error('Niet gevonden op GitHub (bestaat de tak?)');
    if (r.status === 403 || r.status === 429) throw new Error('GitHub vraagt even te wachten (te veel verzoeken); probeer het over een uur opnieuw');
    if (!r.ok) throw new Error(`GitHub gaf fout ${r.status}`);
    return r;
  },

  /* GitHub-API voor deze repo (alleen bij bijwerken). */
  api(pad, accept = 'application/vnd.github+json') { return GH.haal(`https://api.github.com/repos/${GH.REPO}${pad}`, accept); },

  /* Een bestand uit de repo, bij een tak of commit. */
  raw(ref, pad) { return GH.haal(`https://raw.githubusercontent.com/${GH.REPO}/${encodeURIComponent(ref)}/${pad.split('/').map(encodeURIComponent).join('/')}`); },

  /* Is versie a hoger dan b? ("0.10.0" > "0.9.3") */
  nieuwer(a, b) {
    const x = String(a).split('.').map(Number), y = String(b).split('.').map(Number);
    for (let i = 0; i < Math.max(x.length, y.length); i++) {
      if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) > (y[i] || 0);
    }
    return false;
  },

  /* Kijkt welke versie op GitHub staat; bewaart de uitkomst in chrome.storage.local.update en zet de badge. */
  async controleer() {
    const huidig = chrome.runtime.getManifest().version;
    let status;
    try {
      const tak = GH.TAK;
      const m = JSON.parse(await (await GH.raw(tak, 'manifest.json')).text());
      status = { laatste: m.version, beschikbaar: GH.nieuwer(m.version, huidig), tak };
    } catch (e) {
      status = { fout: e.message };
    }
    status.tijd = Date.now();
    await chrome.storage.local.set({ update: status });
    await chrome.action.setBadgeText({ text: status.beschikbaar ? '↑' : '' });
    if (status.beschikbaar) await chrome.action.setBadgeBackgroundColor({ color: '#d97a06' });
    return status;
  },
};
