/* De extensiemap: de map op je computer met manifest.json, die je in chrome://extensions hebt geladen.
 * Chrome vertelt een extensie niet waar die map staat en laat hem er niet zomaar in schrijven. Met de
 * File System Access API wel, als je de map één keer zelf aanwijst. Die keuze (een "handle") bewaren we in
 * IndexedDB. Gebruikt door bijwerken.js (instellingen in de kalender).
 */
globalThis.ExtMap = (() => {
  const db = () => new Promise((ok, nee) => {
    const r = indexedDB.open('jaarplanning-rv', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => ok(r.result);
    r.onerror = () => nee(r.error);
  });
  const kv = async (modus, f) => {
    const d = await db();
    return new Promise((ok, nee) => {
      const tx = d.transaction('kv', modus);
      const r = f(tx.objectStore('kv'));
      tx.oncomplete = () => ok(r?.result);
      tx.onerror = () => nee(tx.error);
    });
  };

  return {
    lees: () => kv('readonly', (s) => s.get('map')).catch(() => null),
    bewaar: (h) => kv('readwrite', (s) => s.put(h, 'map')),
    vergeet: () => kv('readwrite', (s) => s.delete('map')),

    /* Controleert dat de map deze extensie bevat; geeft het manifest uit die map. */
    async controleer(dir) {
      let m;
      try { m = JSON.parse(await (await (await dir.getFileHandle('manifest.json')).getFile()).text()); }
      catch { throw new Error('Deze map bevat geen manifest.json. Kies de map waarin de extensie staat.'); }
      if (m.name !== chrome.runtime.getManifest().name) throw new Error(`Deze map bevat een andere extensie (${m.name}).`);
      return m;
    },

    /* Toestemming om te schrijven; vraagt erom als dat nodig is (alleen direct na een klik). */
    async toestemming(dir) {
      if ((await dir.queryPermission({ mode: 'readwrite' })) === 'granted') return true;
      return (await dir.requestPermission({ mode: 'readwrite' })) === 'granted';
    },

    /* Kiesvenster. Geeft de map, of null bij annuleren. Gooit 'kan-hier-niet' als kiezen op deze plek niet mag
     * (bv. in een ingesloten frame), en een gewone fout bij een verkeerde map. */
    async kies() {
      if (typeof window.showDirectoryPicker !== 'function') throw new Error('Deze browser kan geen map kiezen. Gebruik Chrome of Edge.');
      let dir;
      try { dir = await window.showDirectoryPicker({ id: 'jaarplanning-rv', mode: 'readwrite', startIn: 'documents' }); }
      catch (e) {
        if (e.name === 'AbortError') return null;
        throw Object.assign(new Error('Kiezen lukt hier niet.'), { code: 'kan-hier-niet' });
      }
      await ExtMap.gekozen(dir);
      return dir;
    },

    /* Een gekozen map controleren en onthouden (ook gebruikt door de test, zonder kiesvenster). */
    async gekozen(dir) {
      await ExtMap.controleer(dir);
      await ExtMap.bewaar(dir);
      return dir;
    },
  };
})();
