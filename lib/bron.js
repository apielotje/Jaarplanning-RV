/* De bron: het Excel-bestand op SharePoint. De link staat in de instellingen (chrome.storage.local), nooit in de code.
 * Ophalen gaat met je eigen SharePoint-inlog (cookies), via de gewone SharePoint-REST: alleen lezen.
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

  root.Bron = { leesLink, bestandUrl, excelLink, haal, BronFout };
})(typeof globalThis !== 'undefined' ? globalThis : this);
