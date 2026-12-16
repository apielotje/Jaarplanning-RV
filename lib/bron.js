/* De bron: het Excel-bestand op SharePoint. De link staat in de instellingen (chrome.storage.local), nooit in de code.
 * Ophalen en opslaan gaan met je eigen SharePoint-inlog (cookies), via de gewone SharePoint-REST.
 */
(function (root) {
  'use strict';

  /* Uit een link naar het bestand: { site, id } (Doc.aspx?sourcedoc={guid}) of { site, pad } (directe link naar .xlsx). */
  function leesLink(tekst) {
    let u;
    try { u = new URL(String(tekst).trim()); } catch { return null; }
    if (u.protocol !== 'https:' || !/\.sharepoint\.com$/i.test(u.hostname)) return null;
    let pad = decodeURIComponent(u.pathname).replace(/^\/:[a-z]:\/[a-z]\//i, '/');
    const guid = /\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?/i.exec(u.searchParams.get('sourcedoc') || '');
    const i = pad.toLowerCase().indexOf('/_layouts/');
    if (guid && i >= 0) return { site: u.origin + pad.slice(0, i), id: guid[1].toUpperCase(), naam: u.searchParams.get('file') || null };
    if (/\.xlsx$/i.test(pad)) {
      // /sites/X/Gedeelde documenten/map/bestand.xlsx -> site = /sites/X of /teams/X
      const m = /^(\/(?:sites|teams)\/[^/]+)\//i.exec(pad);
      return { site: u.origin + (m ? m[1] : ''), pad, naam: pad.split('/').pop() };
    }
    return null;
  }

  function bestandUrl(bron) {
    if (bron.id) return `${bron.site}/_api/web/GetFileById('${bron.id}')`;
    return `${bron.site}/_api/web/GetFileByServerRelativePath(decodedurl='${encodeURIComponent(bron.pad.replace(/'/g, "''"))}')`;
  }

  /* Link om het bestand in Excel Online te openen, als het kan op een cel. */
  function excelLink(bron, blad, cel) {
    if (!bron.id) return new URL(bron.site).origin + encodeURI(bron.pad) + '?web=1';
    let url = `${bron.site}/_layouts/15/Doc.aspx?sourcedoc=%7B${bron.id}%7D&action=default`;
    if (blad && cel) url += '&activeCell=' + encodeURIComponent(`'${blad.replace(/'/g, "''")}'!${cel}`);
    return url;
  }

  class BronFout extends Error {
    constructor(code, tekst) { super(tekst); this.code = code; }
  }

  async function haal(bron, fetchFn = root.fetch.bind(root)) {
    const basis = bestandUrl(bron);
    let meta = null;
    try {
      const r = await fetchFn(basis + '?$select=Name,TimeLastModified,ETag,UIVersionLabel', { credentials: 'include', headers: { Accept: 'application/json;odata=nometadata' }, cache: 'no-store' });
      if (r.status === 401 || r.status === 403) throw new BronFout('INLOG', 'Geen toegang: log in op SharePoint en probeer opnieuw.');
      if (r.status === 404) throw new BronFout('NIET_GEVONDEN', 'Bestand niet gevonden. Klopt de link in de instellingen?');
      if (r.ok && /json/.test(r.headers.get('content-type') || '')) meta = await r.json();
      else if (r.ok) throw new BronFout('INLOG', 'SharePoint gaf geen gegevens terug: log in op SharePoint en probeer opnieuw.');
      else throw new BronFout('SERVER', `SharePoint gaf fout ${r.status}.`);
    } catch (e) {
      if (e instanceof BronFout) throw e;
      throw new BronFout('NETWERK', 'SharePoint is niet bereikbaar (geen internet?).');
    }
    const r = await fetchFn(basis + '/$value', { credentials: 'include', cache: 'no-store' });
    if (!r.ok) throw new BronFout(r.status === 401 || r.status === 403 ? 'INLOG' : 'SERVER', `Ophalen mislukt (fout ${r.status}).`);
    const buffer = await r.arrayBuffer();
    const b = new Uint8Array(buffer, 0, 2);
    if (b[0] !== 0x50 || b[1] !== 0x4b) throw new BronFout('INLOG', 'Geen Excel-bestand ontvangen: log in op SharePoint en probeer opnieuw.');
    return { buffer, meta };
  }

  /* Schrijft het hele bestand terug, alleen als het op SharePoint nog dezelfde versie is (If-Match met de ETag).
   * SharePoint wil bij een POST een "form digest" (tegen CSRF); die komt van /_api/contextinfo. */
  async function schrijf(bron, buffer, etag, fetchFn = root.fetch.bind(root)) {
    let r;
    try {
      r = await fetchFn(bron.site + '/_api/contextinfo', { method: 'POST', credentials: 'include', headers: { Accept: 'application/json;odata=nometadata' } });
    } catch { throw new BronFout('NETWERK', 'SharePoint is niet bereikbaar (geen internet?).'); }
    // 401/403 hier terwijl lezen wel lukt = SharePoint weigert een POST vanaf de extensiepagina (gemeten 2026-12-16);
    // Opslaan probeert het dan via een SharePoint-tabblad (lib/tabschrijf.js).
    if (r.status === 401 || r.status === 403) throw new BronFout('GEWEIGERD', `SharePoint weigert opslaan vanaf de extensiepagina (fout ${r.status}).`);
    if (!r.ok) throw new BronFout('SERVER', `SharePoint gaf fout ${r.status} (contextinfo).`);
    const digest = (await r.json()).FormDigestValue;
    try {
      r = await fetchFn(bestandUrl(bron) + '/$value', {
        method: 'POST', credentials: 'include', body: buffer,
        headers: { 'X-HTTP-Method': 'PUT', 'X-RequestDigest': digest, 'If-Match': etag, 'Content-Type': 'application/octet-stream' },
      });
    } catch { throw new BronFout('NETWERK', 'Opslaan mislukt: SharePoint is niet bereikbaar.'); }
    return statusNaOpslaan(r.status);
  }

  /* Uitkomst van de PUT als fout (of true). Ook gebruikt als het opslaan via een SharePoint-tabblad liep. */
  function statusNaOpslaan(status) {
    if (status >= 200 && status < 300) return true;
    const r = { status };
    if (r.status === 412) throw new BronFout('CONFLICT', 'Iemand anders heeft het bestand net gewijzigd.');
    if (r.status === 423) throw new BronFout('VERGRENDELD', 'Het bestand is vergrendeld (iemand heeft het open of uitgecheckt). Probeer het zo opnieuw.');
    if (r.status === 401 || r.status === 403) throw new BronFout('GEWEIGERD', `SharePoint weigert opslaan vanaf de extensiepagina (fout ${r.status}).`);
    throw new BronFout('SERVER', `Opslaan mislukt: SharePoint gaf fout ${r.status}.`);
  }

  root.Bron = { leesLink, bestandUrl, excelLink, haal, schrijf, statusNaOpslaan, BronFout };
})(typeof globalThis !== 'undefined' ? globalThis : this);
