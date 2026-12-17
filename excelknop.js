/* Op de Excel-pagina van de jaarplanning (SharePoint, Doc.aspx) een knopje rechtsonder: "Naar kalender".
 * Alleen als dit het gekoppelde bestand is (zelfde bestands-ID als bron.link, of zelfde pad bij een directe link).
 * De klik vraagt background.js de kalender te openen (of het open tabblad te tonen). */
(async () => {
  if (window.top !== window || document.getElementById('jprv-knop')) return;
  const { bron } = await chrome.storage.local.get('bron');
  const link = bron && bron.link;
  if (!link) return;
  const guid = s => ((decodeURIComponent(s).match(/sourcedoc=\{?([0-9a-f-]{36})/i) || [])[1] || '').toLowerCase();
  const hier = location.href;
  const id = guid(link);
  const zelfde = id ? guid(hier) === id
    : decodeURIComponent(new URL(hier).pathname).toLowerCase() === decodeURIComponent(new URL(link).pathname).toLowerCase();
  if (!zelfde) return;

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
  const svg = knop.querySelector('svg');
  Object.assign(svg.style, { width: '17px', height: '17px', fill: 'none', stroke: 'currentColor', strokeWidth: '1.7', strokeLinecap: 'round' });
  knop.onmouseenter = () => { s.opacity = '1'; s.background = '#115ea3'; };
  knop.onmouseleave = () => { s.opacity = '.92'; s.background = '#0f6cbd'; };
  knop.onclick = () => chrome.runtime.sendMessage({ open: 'kalender' });
  document.documentElement.append(knop);
})().catch(() => {});
