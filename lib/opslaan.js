/* Een wijziging opslaan in Excel:
 *   1. het bestand vers ophalen (met ETag), 2. de bewerking toepassen op die versie, 3. het resultaat opnieuw lezen
 *   als controle, 4. terugschrijven met If-Match. Heeft iemand het intussen gewijzigd (412), dan één keer opnieuw.
 * Zo werkt de kalender nooit op een oude versie: een wijziging van een collega kan niet worden overschreven.
 *
 * bewerking(doc, planning) past doc aan (zie Bewerk) en geeft een resultaat terug.
 * Voor ongedaan maken bewaart voerUit per aangepaste cel de regels van voor en na.
 */
(function (root) {
  'use strict';

  async function voerUit(bron, bewerking, opties = {}) {
    const fetchFn = opties.fetch || root.fetch.bind(root);
    let laatsteFout = null;
    for (let poging = 1; poging <= 2; poging++) {
      const { buffer, meta } = await root.Bron.haal(bron, fetchFn);
      const planning = await root.Planning.leesBestand(buffer);
      const doc = await root.Bewerk.open(buffer, planning.blad);
      const cellen = new Set();
      const regelsVoor = {};
      const spion = {
        ...doc,
        regels: ref => doc.regels(ref),
        zetRegels: (ref, r) => { if (!cellen.has(ref)) { regelsVoor[ref] = doc.regels(ref); cellen.add(ref); } doc.zetRegels(ref, r); },
        basisRpr: doc.basisRpr, letterKleur: doc.letterKleur,
      };
      const resultaat = bewerking(spion, planning);
      if (!cellen.size) return { resultaat, ongewijzigd: true };
      const nieuw = await doc.bouw();

      // Controle: het nieuwe bestand moet goed te lezen zijn, met dezelfde weken; buiten de aangepaste cellen
      // moeten alle items precies hetzelfde zijn.
      const na = await root.Planning.leesBestand(nieuw);
      const buiten = p => p.items.filter(i => !cellen.has(i.bron.cel)).map(i => i.id + '|' + i.origineel + '|' + i.nieuw).sort().join('\n');
      if (na.weken.length !== planning.weken.length || buiten(na) !== buiten(planning)) {
        throw new root.Bewerk.BewerkFout('CONTROLE', 'De controle na het aanpassen klopte niet; er is niets opgeslagen.');
      }
      const regelsNa = {};
      const docNa = await root.Bewerk.open(nieuw, planning.blad);
      for (const ref of cellen) regelsNa[ref] = docNa.regels(ref);

      try {
        // Weigert SharePoint de POST vanaf de extensiepagina, dan via een SharePoint-tabblad (opties.viaTab).
        if (opties.viaTab && opties.viaTabEerst && opties.viaTabEerst()) await opties.viaTab(bron, nieuw, meta.ETag);
        else {
          try { await root.Bron.schrijf(bron, nieuw, meta.ETag, fetchFn); }
          catch (e) {
            if (e.code !== 'GEWEIGERD' || !opties.viaTab) throw e;
            await opties.viaTab(bron, nieuw, meta.ETag);
          }
        }
        return { resultaat, cellen: [...cellen], terug: { blad: planning.blad, voor: regelsVoor, na: regelsNa }, planning: na };
      } catch (e) {
        laatsteFout = e;
        if (e.code !== 'CONFLICT') throw e;
      }
    }
    throw laatsteFout;
  }

  /* Ongedaan maken: alleen als de cellen nog precies zo zijn als wij ze achterlieten. */
  function terugBewerking(terug) {
    return doc => {
      for (const ref of Object.keys(terug.na)) {
        if (JSON.stringify(doc.regels(ref)) !== JSON.stringify(terug.na[ref])) {
          throw new root.Bewerk.BewerkFout('VERANDERD', 'Er is intussen iets anders in die cel veranderd; ongedaan maken kan niet meer. Gebruik eventueel de versiegeschiedenis in SharePoint.');
        }
      }
      for (const ref of Object.keys(terug.voor)) doc.zetRegels(ref, terug.voor[ref]);
      return { cellen: Object.keys(terug.voor) };
    };
  }

  root.Opslaan = { voerUit, terugBewerking };
})(typeof globalThis !== 'undefined' ? globalThis : this);
