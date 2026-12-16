/* Opslaan via een SharePoint-tabblad.
 *
 * SharePoint laat de extensiepagina wel lezen, maar weigert een POST (contextinfo/opslaan) vanaf chrome-extension://
 * (401/403, gemeten 2026-12-16 in de echte Chrome). Vanaf een pagina op SharePoint zelf werkt dezelfde POST wel
 * (gemeten bij de schrijftest). Daarom: een SharePoint-tabblad op de achtergrond openen (een kleine REST-pagina van
 * het bestand zelf), daarin dezelfde twee stappen uitvoeren en het tabblad weer sluiten.
 * Nodig: permissie "scripting" en de host-permissie voor *.sharepoint.com (die er al is).
 */
(function (root) {
  'use strict';

  const naarBase64 = buffer => {
    const b = new Uint8Array(buffer);
    let s = '';
    for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
    return btoa(s);
  };

  /* Draait IN het SharePoint-tabblad (wereld MAIN, dus precies als de pagina zelf). Alleen JSON terug. */
  async function inTab(site, bestand, b64, etag) {
    try {
      let r = await fetch(site + '/_api/contextinfo', { method: 'POST', credentials: 'include', headers: { Accept: 'application/json;odata=nometadata' } });
      if (!r.ok) return { stap: 'contextinfo', status: r.status };
      const digest = (await r.json()).FormDigestValue;
      const bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
      r = await fetch(bestand + '/$value', {
        method: 'POST', credentials: 'include', body: bytes,
        headers: { 'X-HTTP-Method': 'PUT', 'X-RequestDigest': digest, 'If-Match': etag, 'Content-Type': 'application/octet-stream' },
      });
      return { stap: 'opslaan', status: r.status };
    } catch (e) {
      return { stap: 'netwerk', status: 0, fout: String(e) };
    }
  }

  const wacht = ms => new Promise(r => setTimeout(r, ms));

  async function schrijf(bron, buffer, etag) {
    const { Bron } = root;
    const bestand = Bron.bestandUrl(bron);
    let tab;
    try { tab = await chrome.tabs.create({ url: bestand + '?$select=Name', active: false }); }
    catch { throw new Bron.BronFout('GEWEIGERD', 'Kon geen SharePoint-tabblad openen om op te slaan.'); }
    try {
      // wachten tot de pagina geladen is (dan mag het script erin)
      let klaar = false, fout = '';
      for (let i = 0; i < 60 && !klaar; i++) {
        try {
          const [{ result }] = await chrome.scripting.executeScript({ target: { tabId: tab.id }, func: () => location.origin + '|' + document.readyState });
          klaar = result.startsWith(new URL(bron.site).origin) && result.endsWith('complete');
        } catch (e) { fout = String((e && e.message) || e); /* nog niet geladen */ }
        if (!klaar) await wacht(250);
      }
      if (!klaar) {
        console.error('[Jaarplanning RV] tabblad om op te slaan:', fout);
        throw new Bron.BronFout('NETWERK', 'Het SharePoint-tabblad om op te slaan laadde niet' + (fout ? ` (${fout})` : '') + '.');
      }
      const [{ result: uit }] = await chrome.scripting.executeScript({
        target: { tabId: tab.id }, world: 'MAIN', func: inTab, args: [bron.site, bestand, naarBase64(buffer), etag],
      });
      if (!uit || uit.stap === 'netwerk') throw new Bron.BronFout('NETWERK', 'Opslaan mislukt: SharePoint is niet bereikbaar.');
      if (uit.status === 401 || uit.status === 403) {
        throw new Bron.BronFout(uit.stap === 'contextinfo' ? 'INLOG' : 'GEEN_RECHT', uit.stap === 'contextinfo'
          ? 'Geen toegang: log in op SharePoint en probeer opnieuw.'
          : 'Je mag dit bestand niet wijzigen (of je bent uitgelogd).');
      }
      if (uit.stap === 'contextinfo') throw new Bron.BronFout('SERVER', `SharePoint gaf fout ${uit.status} (contextinfo).`);
      return Bron.statusNaOpslaan(uit.status);
    } finally {
      chrome.tabs.remove(tab.id).catch(() => {});
    }
  }

  root.TabSchrijf = { schrijf, inTab };
})(typeof globalThis !== 'undefined' ? globalThis : this);
