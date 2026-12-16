/* Klik op het icoon: open de kalender, of ga naar het tabblad waar hij al open staat.
 * runtime.getContexts ziet de eigen tabbladen zonder de permissie "tabs" (die zou om je geschiedenis vragen). */
chrome.action.onClicked.addListener(async () => {
  const url = chrome.runtime.getURL('kalender.html');
  const [ctx] = await chrome.runtime.getContexts({ contextTypes: ['TAB'], documentUrls: [url] });
  if (ctx && ctx.tabId >= 0) {
    await chrome.tabs.update(ctx.tabId, { active: true });
    if (ctx.windowId >= 0) await chrome.windows.update(ctx.windowId, { focused: true });
  } else {
    await chrome.tabs.create({ url });
  }
});
