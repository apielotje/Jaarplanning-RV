/* Op SharePoint, bij het gekoppelde bestand (zelfde bestands-ID als bron.link, of zelfde pad bij een directe link):
 * - Wie de Excel-pagina opent, komt in de kalender (dit tabblad wordt de kalender, of het open kalendertabblad komt
 *   naar voren en dit tabblad gaat dicht).
 * - Behalve als je vanuit de kalender naar Excel gaat (link met jprv=excel, of een klik daarop in de laatste minuut):
 *   dan blijft Excel open, ook na verversen (sessionStorage), met rechtsonder een knopje "Naar kalender". */
(async () => {
  if (window.top !== window) return;
  const { bron, excelDoorlaten } = await chrome.storage.local.get(['bron', 'excelDoorlaten']);
  const link = bron && bron.link;
  if (!link) return;
  const guid = s => { try { s = decodeURIComponent(s); } catch {} return ((s.match(/sourcedoc=\{?([0-9a-f-]{36})/i) || [])[1] || '').toLowerCase(); };
  const pad = s => { try { return decodeURIComponent(new URL(s).pathname).toLowerCase(); } catch { return ''; } };
  const hier = location.href, id = guid(link);
  if (!(id ? guid(hier) === id : pad(hier) === pad(link))) return;

  const viaKalender = /[?&]jprv=excel\b/.test(hier) || sessionStorage.getItem('jprv-excel') === '1'
    || (excelDoorlaten && Date.now() - excelDoorlaten < 60000);
  if (!viaKalender) { chrome.runtime.sendMessage({ open: 'kalender', vervang: true }); return; }
  sessionStorage.setItem('jprv-excel', '1');
  if (excelDoorlaten) chrome.storage.local.remove('excelDoorlaten');

  if (document.readyState === 'loading') await new Promise(r => document.addEventListener('DOMContentLoaded', r, { once: true }));
  if (document.getElementById('jprv-knop')) return;
  const knop = document.createElement('button');
  knop.id = 'jprv-knop';
  knop.type = 'button';
  knop.title = 'Open de jaarplanning als kalender (extensie Jaarplanning RV)';
  knop.innerHTML = '<svg viewBox="0 0 20 20" aria-hidden="true"><rect x="3" y="4.5" width="14" height="12" rx="2"/><path d="M3 8.5h14M7 3v3M13 3v3"/></svg><span>Naar kalender</span>';
  const s = knop.style;
  Object.assign(s, {
    position: 'fixed', right: '18px', bottom: '64px', zIndex: '2147483647', display: 'inline-flex', alignItems: 'center', gap: '6px',
    height: '34px', padding: '0 14px 0 11px', border: '0', borderRadius: '17px', background: '#0f6cbd', color: '#fff',
    font: '600 13px "Segoe UI", system-ui, sans-serif', cursor: 'pointer', boxShadow: '0 2px 8px rgba(0,0,0,.28)', opacity: '.92'
  });
  Object.assign(knop.querySelector('svg').style, { width: '17px', height: '17px', fill: 'none', stroke: 'currentColor', strokeWidth: '1.7', strokeLinecap: 'round' });
  knop.onmouseenter = () => { s.opacity = '1'; s.background = '#115ea3'; };
  knop.onmouseleave = () => { s.opacity = '.92'; s.background = '#0f6cbd'; };
  knop.onclick = () => chrome.runtime.sendMessage({ open: 'kalender' });
  document.documentElement.append(knop);
})().catch(() => {});
