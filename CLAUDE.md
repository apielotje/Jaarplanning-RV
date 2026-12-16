# Jaarplanning RV: projectcontext

Eigen Chrome-extensie (Manifest V3) die de jaarplanning van RV (een Excel-bestand op SharePoint) als **maandkalender**
toont. Excel blijft de bron: collega's werken er gewoon in, deze extensie is alleen voor de gebruiker zelf.
Zelfde stijl als apielotje/Simulise-RV en Outlook-RV (Nederlandse namen, geen bibliotheken).

## Regels
- **De repo is openbaar.** Nooit het xlsx-bestand, geëxtraheerde JSON, schermafdrukken of echte celtekst (namen van
  collega's of studenten) in de repo, ook niet in tests. Tests maken hun eigen nep-xlsx (`tools/test.js`).
- De link naar het bestand staat alleen in `chrome.storage.local` (`bron.link`, opgeschoond tot site + bestands-ID, geen
  share-code; niet gesynct via het Chrome-account), nooit in de code.
- Versie 1 is **alleen lezen**. Schrijven komt pas na een test op een kopie, met akkoord van de gebruiker.
- Versie ophogen alleen bij codewijzigingen: fix = 0.x.Y, nieuwe functie = 0.X.0. Voor elke push `node tools/test.js`
  (deel 2 met Playwright uit een tijdelijke map via `NODE_PATH`).

## Opbouw
- `background.js`: klik op het icoon opent `kalender.html` (of gaat naar het open tabblad; `runtime.getContexts`, dus
  geen permissie "tabs" nodig).
- `lib/xlsx.js` (`Xlsx`): zip uitpakken met `DecompressionStream('deflate-raw')`, eigen kleine XML-lezer (geen DOM, draait
  ook in Node), per cel tekst + stukken met kleur (rich text) + vulkleur + letterkleur. Themakleuren met tint zoals Excel
  (thema 8 + 0.8 = `DEEBF7`, thema 9 + 0.6 = `C5E0B4`, gemeten).
- `lib/planning.js` (`Planning`): cellen -> weken + items. Blokken = rijen met >= 3 cellen "week NN". Per blok, vanaf die
  rij: +1 maandag (Excel-datum of tekst d-m-jjjj), +2 lesweek, +3 thema, +4 activiteiten, +5 vaste overleggen. Periode =
  tekst "periode N" in kolom A. Elke regel in een cel = item, met `bron { cel, regels[] }` (voor bewerken later).
  Regelvormen (gemeten in de echte planning 26-27): "di 22-9 …", "Wo-4-11 …", "18-1 13.00 …", "ma 31-08 of di 01-09 …",
  "ma 25-1 en di 26-1 …", "vr 8-1 t/m zo 10-1", "Wo 30 september …", "Wo 25 …" (dagnummer), "di Teamvergadering"
  (alleen dag), "di,wo,do", "vrij 13-11", tijden "13:00", "9.00- 13.00", "15:00-16:00", "15-19" (uren, geen datum).
  Regel zonder datum: na een lege regel of bovenaan = hele week; direct onder een item = vervolg van de titel, behalve
  als hij met een tijd begint (nieuw item, zelfde dag) of van kleur wisselt (zwart -> rood = nieuw item).
  "MA-brede" is geen maandag (dagnaam alleen gevolgd door spatie, komma, & of einde).
  `let_op`: "datum valt niet in deze week", "dag past niet bij de datum" (fouten in de planning zelf).
  **Rood = nieuw** (gebruiker: nieuwe dingen worden rood gezet en later weer zwart). Regel is rood als > de helft van de
  tekens rood is (rich text per stuk, anders letterkleur van de cel).
- `lib/bron.js` (`Bron`): link (Doc.aspx?sourcedoc={guid} of directe .xlsx-link) -> `{ site, id | pad }`. Ophalen via
  SharePoint-REST `GetFileById('guid')` (meta: TimeLastModified, ETag) en `/$value`, met `credentials: 'include'`
  (eigen inlog, `host_permissions` `https://*.sharepoint.com/*`). Fouten als `BronFout` met code INLOG, NIET_GEVONDEN,
  NETWERK, SERVER. HTML in plaats van een zip = niet ingelogd. `excelLink(bron, blad, cel)` met `activeCell='blad'!cel`.
- `kalender.html/.css/.js`: maandraster (kolom Week + ma t/m zo, weekend smaller). Weekkolom: weeknummer, periode,
  lesweek, thema (rode stukken rood), items voor de hele week; achtergrond = kleur uit Excel. Dagen krijgen een zachte
  tint als de week een andere kleur heeft dan de meest voorkomende (vakantie, finish, eindweek). Overleggen grijs.
  Klik op een item = details met de originele regel, cel en regelnummer en "Open deze cel in Excel".
  Schakelaars Overleggen / Alleen nieuw (`chrome.storage.local.weergave`), zoeken markeert. `activeCell` in de Excel-link gecontroleerd op het echte bestand (2026-12-16): Excel Online opent op die cel. Pijltjes = maand, T = vandaag,
  Esc = details dicht. `?maand=jjjj-mm` in het adres. Laatste versie in `chrome.storage.local.cache` (direct tonen),
  vernieuwt bij openen en als het tabblad na 5 min weer zichtbaar wordt.

## Gemeten (2026-12-16)
- Het bestand heeft de bladen "JAARPLANNING RV" (4 periodes x 12 weken, kolommen B-M, blokken op rij 3, 10, 17, 24) en
  "Checklist". Rijen 7/14/21/28 activiteiten, 8/15/22/29 overleg. Maandagen zijn echte Excel-datums.
- SharePoint-REST met de cookies van de gebruiker werkt (GET, vanaf de SharePoint-pagina zelf). Dat het ook vanaf de
  extensiepagina werkt (`credentials: 'include'` met host-permissie) is nog niet in de echte Chrome gecontroleerd.
- **Aanname, niet gemeten:** Graph/Office.js kunnen geen rood en zwart in één cel schrijven. Plan voor bewerken
  (versie 2): de xlsx-XML gericht aanpassen en terugzetten met ETag-controle. Eerst beide testen op een kopie
  (ook de vergrendeling door Excel Online).
