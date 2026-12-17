importScripts('github.js');

/* Klik op het icoon: open de kalender, of ga naar het tabblad waar hij al open staat.
 * runtime.getContexts ziet de eigen tabbladen zonder de permissie "tabs" (die zou om je geschiedenis vragen). */
async function openKalender(zoek = '', vervangTab = null) {
  const url = chrome.runtime.getURL('kalender.html');
  // Ook een kalender met iets achter het adres (?weergave=…, ?maand=…) telt als open.
  const ctx = (await chrome.runtime.getContexts({ contextTypes: ['TAB'] })).find(c => c.documentUrl && c.documentUrl.split(/[?#]/)[0] === url);
  if (ctx && ctx.tabId >= 0) {
    await chrome.tabs.update(ctx.tabId, { active: true });
    if (ctx.windowId >= 0) await chrome.windows.update(ctx.windowId, { focused: true });
    if (vervangTab != null) await chrome.tabs.remove(vervangTab).catch(() => {});
  } else if (vervangTab != null) {
    await chrome.tabs.update(vervangTab, { url: url + zoek });
  } else {
    await chrome.tabs.create({ url: url + zoek });
  }
}
chrome.action.onClicked.addListener(() => openKalender());
// excelknop.js: knopje "Naar kalender" (open/toon de kalender) en de Excel-pagina zelf vervangen door de kalender
// (vervang: staat de kalender al open, dan dat tabblad tonen en het Excel-tabblad sluiten).
chrome.runtime.onMessage.addListener((m, afzender) => {
  if (m && m.open === 'kalender' && afzender.tab) openKalender('', m.vervang ? afzender.tab.id : null).catch(() => {});
});

/* Na bijwerken (bijwerken.js) herlaadt de extensie en sluit Chrome het kalendertabblad: open het weer. */
async function heropenNaUpdate() {
  const { heropenKalender } = await chrome.storage.local.get('heropenKalender');
  if (heropenKalender == null) return;
  await chrome.storage.local.remove('heropenKalender');
  await openKalender(typeof heropenKalender === 'string' && heropenKalender.startsWith('?') ? heropenKalender : '');
}

// Elk uur kijken of er op GitHub een nieuwere versie staat (zie github.js); ook bij installeren, bijwerken en opstarten.
chrome.alarms.create('controleer', { delayInMinutes: 1, periodInMinutes: 60 });
chrome.alarms.onAlarm.addListener((a) => { if (a.name === 'controleer') GH.controleer(); });
chrome.runtime.onInstalled.addListener(() => { GH.controleer(); heropenNaUpdate().catch(() => {}); });
chrome.runtime.onStartup.addListener(() => { GH.controleer(); chrome.storage.local.remove('heropenKalender'); });
