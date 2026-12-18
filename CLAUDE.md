# Jaarplanning RV: projectcontext

Eigen Chrome-extensie (Manifest V3) die de jaarplanning van RV (een Excel-bestand op SharePoint) als **maandkalender**
toont. Excel blijft de bron: collega's werken er gewoon in, deze extensie is alleen voor de gebruiker zelf.
Zelfde stijl als apielotje/Simulise-RV en Outlook-RV (Nederlandse namen, geen bibliotheken).

## Regels
- **De repo is openbaar.** Nooit het xlsx-bestand, geëxtraheerde JSON, schermafdrukken of echte celtekst (namen van
  collega's of studenten) in de repo, ook niet in tests. Tests maken hun eigen nep-xlsx (`tools/test.js`).
- De link naar het bestand staat alleen in `chrome.storage.local` (`bron.link`, opgeschoond tot site + bestands-ID, geen
  share-code; niet gesynct via het Chrome-account), nooit in de code.
- Bewerken (0.2.0) schrijft naar het echte bestand. Testen op de echte planning mag (gebruiker: versiegeschiedenis is het
  vangnet), maar testregels herkenbaar maken ("TEST … (mag weg)") en direct weer weghalen. Het bestand **niet** zelf in
  Excel Online openen: dat slaat weergave-wijzigingen op als nieuwe versie en zet een slot.
- Versie ophogen alleen bij codewijzigingen: fix = 0.x.Y, nieuwe functie = 0.X.0. Voor elke push `node tools/test.js`
  (deel 2 met Playwright uit een tijdelijke map via `NODE_PATH`).

## Opbouw
- `background.js`: klik op het icoon opent `kalender.html` (of gaat naar het open tabblad, ook met `?…` erachter;
  `runtime.getContexts`, dus geen permissie "tabs" nodig).
- `excelknop.js` (content script op `https://*.sharepoint.com/*`, document_start), alleen bij het gekoppelde bestand
  (sourcedoc-GUID uit `bron.link`, of zelfde pad). **0.10.0 (gebruiker):** wie de Excel-pagina zelf opent, komt in de
  kalender: bericht `{ open: 'kalender', vervang: true }`, background.js maakt van dat tabblad de kalender. **0.10.1
  (gebruiker): alles in hetzelfde tabblad**, geen nieuw tabblad: Excel -> kalender, Open in Excel / Open cel in Excel
  (geen target) en het knopje "Naar kalender" (ook vervang). Alleen "Open SharePoint" bij INLOG blijft een nieuw tabblad. Links naar Excel vanuit de kalender (`naarExcel`: knop Open in
  Excel, Open cel in Excel, Open SharePoint bij INLOG) krijgen `jprv=excel` en zetten `excelDoorlaten` (tijd, 60 s geldig,
  voor als SharePoint de parameter weglaat): dan blijft Excel open, ook na verversen (`sessionStorage` `jprv-excel`), met
  rechtsonder het knopje "Naar kalender" (0.9.0). Niet gemeten in de echte Excel Online: plek van het knopje, en of
  `jprv=excel` de omleiding van `:x:/r/`-links overleeft (daarom `excelDoorlaten`). `Bron.excelLink` zelf blijft zonder
  `jprv` (de opgeschoonde `bron.link` komt daaruit).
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
- `lib/bewerk.js` (`Bewerk`): één cel gericht aanpassen in de xlsx. Cel = regels, regel = stukken `{ t, rpr }` (ruwe
  `<rPr>`, dus rood/zwart per regel blijft staan). Gewijzigde cel krijgt een nieuwe `<si>` achteraan sharedStrings
  (uniqueCount+1; de oude blijft als wees staan, Excel ruimt die op), de cel wordt `<c r s t="s"><v>n</v></c>`; lege cel =
  `<c r s/>`; ontbrekende cel/rij wordt op kolom-/rijvolgorde ingevoegd. Nieuwe tekst krijgt de letter van de cel
  (font -> rPr, `name` -> `rFont`) met `color rgb FFFF0000` (rood) of `FF000000` (zwart). Het enter-teken hoort bij het
  eind van de vorige regel (zoals Excel). `regelTekst` schrijft in de stijl van de planning: "wo 4-11 14:00 Titel",
  overleg "di Titel", reeks "wo 26-8 t/m vr 28-8 Titel", hele week alleen de titel. Bewerkingen `voegToe` / `verwijder` /
  `kleur` / `wijzig` (= verwijder + voegToe, ook naar een andere week) / `kop` (weekkop: thema + lesweek;
  gewijzigde of nieuwe regels rood, ongewijzigde regels houden hun stukken, rood uit = rode stukken zwart). **Elke bewerking controleert zichzelf** door de cel
  opnieuw te lezen met Planning: alle andere items in de cel moeten gelijk blijven en het nieuwe item moet er zo staan;
  anders een andere plek proberen (na de laatste regel van die dag, met/zonder lege regel, onderaan, bovenaan) of weigeren
  (`PLAATSING`). Item terugvinden op regelnummer + tekst, anders op tekst als die één keer voorkomt, anders `VERANDERD`.
  Weghalen van een item met daaronder een tijdregel ("13:00 …") zet de datum voor die tijdregel.
- `lib/controle.js` (`Controle.zoek`): notatie en foute datums. Herschrijft alleen het begin van een regel (dag, datum,
  tijd) naar "wo 4-11 14:00 Titel"; verbindingen (en/of/t/m/,) en de titel blijven. Notatie telt alleen als de nieuwe
  regel precies hetzelfde gelezen wordt (soort, datums, tijd, titel); anders geen voorstel. Fout (dag past niet bij de
  datum, datum niet in de week): keuzes "datum klopt" en "dag klopt", standaard "laten". `planning.problemen` alleen
  melden. Alleen de eerste regel van een item; items met iets in de wachtrij worden overgeslagen.
  `Bewerk.herschrijf` doet de gekozen regels in één wachtrij-opdracht (`controle`, één versie, één keer ongedaan
  maken): aantal regels blijft gelijk, alleen het veranderde stuk tekst krijgt nieuwe opmaak (`vervangTekst`), per cel
  gecontroleerd dat alle items gelijk blijven op de verwachte datums na; anders wordt die cel overgeslagen.
  Knop met vinkje en teller in de kop, venster `#controleDialoog`.
- `lib/tabschrijf.js` (`TabSchrijf`): SharePoint weigert de POST (contextinfo) vanaf de extensiepagina met 401/403
  (gemeten in de echte Chrome, 0.3.0), terwijl lezen wel werkt. `Bron.schrijf` geeft dan `GEWEIGERD` en Opslaan schrijft
  via een SharePoint-tabblad op de achtergrond (`chrome.tabs.create` met de REST-url van het bestand, `active: false`;
  `scripting.executeScript` in wereld MAIN doet contextinfo + PUT; tabblad weer dicht). Na één keer gaat de kalender
  meteen via het tabblad. In de test ziet Playwright een door de extensie geopend tabblad pas na het eerste verzoek;
  daarom opent de test (alleen daar) eerst about:blank.
- `lib/opslaan.js` (`Opslaan.voerUit`): vers ophalen (ETag) -> bewerking -> controle (nieuw bestand leesbaar, zelfde weken,
  alle items buiten de aangepaste cellen gelijk) -> `Bron.schrijf` (POST `/_api/contextinfo` voor de digest, dan POST
  `/$value` met `X-HTTP-Method: PUT` en `If-Match`). 412 = één keer opnieuw vanaf vers. Geeft `terug { voor, na }` per cel
  voor ongedaan maken (`terugBewerking`: alleen als de cel nog precies `na` is).
- `github.js` + `map.js` + `bijwerken.js`: bijwerken vanaf deze openbare repo, overgenomen van Simulise-RV (zelfde
  werkwijze, zie daar). background.js kijkt elk uur (`alarms`) via raw.githubusercontent.com naar manifest.json van
  main en zet badge ↑; de instellingen tonen een stip en de knop "Bijwerken naar x". Bijwerken: commit + git tree via de
  API (2 vragen), alleen afwijkende bestanden (git-hash) ophalen, manifest als laatste schrijven in de gekozen
  extensiemap (File System Access, handle in IndexedDB `jaarplanning-rv`), dan `runtime.reload()`. Dat sluit het
  kalendertabblad; `heropenKalender` (het adres) laat background.js het weer openen. Niet tijdens opslaan naar Excel.
- **Labels** volgen de rij in Excel: activiteitenrij = Activiteit, overlegrij = Vergadering, en in de overlegrij met
  "studentbespr" = Studentbespreking (gemeten: in de overlegrij staan teamvergaderingen, module-overleg, evaluaties en
  studentbesprekingen, geschreven als "studentbespr…" of voluit). Knopjes in de kop om labels te verbergen
  (`weergave.labels`; vervangt het oude vinkje Overleggen). "Nieuw" is een label zoals de rest (`weergave.toon`
  { nieuw, gewoon }): klik = rode items tonen/verbergen. Ctrl+klik op elk label = alleen dat label (bij Nieuw: alleen
  rode items), nog een Ctrl+klik = alles weer aan. Staan alle labels uit behalve Nieuw, dan alle rode items (`toonbaar`). "periode 2" wordt overal getoond als "P2" (`kortP`). Kop is één regel: titel verborgen, Kantelen/Open in Excel als icoon; de kop breekt nooit af (flex-wrap: nowrap):
  eerst krimpen de labelnamen (…), dan de titel; onder 1150px Nieuw als alleen +, onder 1100px alleen bolletjes. Test
  controleert één regel bij 1920-860px in maand/lijst/periode. Kolom A is leeg; er zijn geen andere inhoudsrijen.
- Instelling **weekend tonen** (`weergave.weekend`). **Kantelen** in de periodeweergave (`weergave.gekanteld`): weken als
  kolommen en dagen als rijen, zoals in Excel. **Vandaag** scrolt naar vandaag (of de eerstvolgende week in de planning)
  en laat die cel even oplichten.
- **Lijst** (weergave `lijst`, toets L): het hele schooljaar als platte tabel, één regel per item, geen
  weekkoppen (week · P, wanneer, tijd, titel met …, label, cel); wel periodekopjes en een dunne gekleurde regel voor
  bijzondere weken (andere kleur: vakantie e.d.), ook zonder items; geen vinkjes in die regels, volgt de labelknopjes, zoeken filtert hier. Klik op rij = selecteren (Shift = reeks), titel = details,
  "Alles kopiëren". Td-klassen niet `cel`/`label` noemen (botst met de kalenderopmaak).
- **Selectie** (`staat.selectie`, ids): Ctrl/Shift+klik op een item, knop Selecteren in de details of vinkjes in de lijst.
  Balk onderaan: Kopiëren (elk item een regel "wo 4-11 14:00 Titel", hele week "week 45 Titel"), Maak zwart/rood,
  Verwijderen. Eén wachtrij-opdracht `bulk` -> `Bewerk.bulk(doc, planning, items, 'kleur'|'verwijderen', rood)`: per cel
  op een kladversie (kleur eerst alles samen, anders één voor één; weghalen van onder naar boven), mislukte cel overgeslagen
  (`overgeslagen`, in de melding). Eén versie, één keer ongedaan maken. Esc heft de selectie op.
- **Checklist** (weergave `checklist`, toets C): blad met "checklist" in de naam (`planning.checklist { blad, punten }`,
  lib/checklist.js). Opbouw van dat blad niet gemeten: elke rij met tekst = punt (cellen · gescheiden, `hoofd` = langste
  cel), rij met één vette/gekleurde cel = kopje. Advies per punt = woordvergelijking met alle items (groen = waarschijnlijk,
  gestippeld = lijkt erop, anders "niet gevonden" + "In planning" = formulier met titel). **0.11.0 (gebruiker: vinkjes
  stonden los in de tekst):** vinkjes in het blad worden herkend en uit de tekst gehaald (`vink`, `vinkCel`): TRUE/FALSE-cel,
  cel met alleen ✓ ✔ ☑ ✅ x v ja ok / ☐ ✗ ☒ nee, Wingdings ü þ / Wingdings 2 P R, of zo'n teken voor/achter de tekst
  (welke vorm de echte checklist gebruikt is niet gemeten). Vinkje in Excel = afgewerkt, tenzij hier anders gezet.
  ✓-knopje naast elk voorstel = "klopt": punt afgevinkt met dat item (daarna alleen dat item, groen). **0.12.0:** ✕ = "klopt
  niet": voorstel weg voor dat punt (`checklistNee` { sleutel: [originele regel in kleine letters] }), het volgende
  voorstel schuift door; "↺ n afgewezen" zet ze terug, zonder voorstellen staat er "geen andere voorstellen". Afvinken alleen
  lokaal (`checklistKlaar`, sleutel = tekst, waarde datum | { datum, item } | false = hier uit, Excel aan), Excel verandert niet.
- Wachtende items: ◷ en doorzichtig, **geen** gestippelde rand (gebruiker).
- `kalender.html/.css/.js`: weergaven **Week / Maand / Periode / Schooljaar** (knoppen in de kop, toetsen W/M/P/J,
  bewaard in `weergave.weergave`, adres `?weergave=…&datum=jjjj-mm-dd`; oud `?maand=jjjj-mm` werkt nog). `bereik()`
  geeft per weergave de rijen (weken en tussenkopjes), titel en vorige/volgende (week, maand, periode; schooljaar
  heeft geen vorige/volgende). Periode en schooljaar volgen de weken uit de planning; een gat ertussen wordt een
  gestreept kopje "n weken niet in de planning". Alle weergaven delen hetzelfde raster: maandraster Weekkolom: weeknummer, periode,
  lesweek, thema (rode stukken rood), items voor de hele week; achtergrond = kleur uit Excel. Dagen krijgen een zachte
  tint als de week een andere kleur heeft dan de meest voorkomende (vakantie, finish, eindweek). Overleggen grijs.
  Klik op een item = details met de originele regel, cel en regelnummer en "Open deze cel in Excel".
  Schakelaars Overleggen / Alleen nieuw (`chrome.storage.local.weergave`). **Zoeken** (0.8.1, gebruiker: meer contrast): treffer = `.item.zoektreffer` (fel geel, donkere rand), andere items vervagen (`body.zoekt`), het woord licht op (`mark.zoekwoord`, ook in de lijst), zoekveld geel met teller (treffers in beeld, rood bij 0). Klasse niet `treffer` noemen: die is van de checklist-chips en maakte de markering onzichtbaar. `activeCell` in de Excel-link gecontroleerd op het echte bestand (2026-12-16): Excel Online opent op die cel. Pijltjes = maand, T = vandaag,
  Esc = details dicht. `?maand=jjjj-mm` in het adres. Laatste versie in `chrome.storage.local.cache` (direct tonen),
  vernieuwt bij openen en als het tabblad na 5 min weer zichtbaar wordt.
  **Bewerken:** knop Nieuw (N), plus per dag (en dubbelklik) en per week (hele week), Bewerken / Maak zwart / Maak rood
  in de details, Verwijderen in het formulier, slepen naar een dag of de weekkolom = verplaatsen. Weekkop (thema zoals Expo/Open dag, lesweek) aanpassen via het
  potloodje in de weekkolom of een klik op thema/lesweek (`#kopDialoog`, gaat ook via de wachtrij). Het formulier toont hoe
  de regel in Excel komt en in welke cel. Nieuw en gewijzigd = standaard rood (afspraak gebruiker), uitvinken mag.
  Alles gaat via de **wachtrij** (`chrome.storage.local.wachtrij`, overleeft sluiten): meteen getoond als "wacht op
  Excel" (◷), daarna één voor één opgeslagen. VERGRENDELD/CONFLICT/NETWERK/SERVER/INLOG = elke minuut opnieuw (en bij
  terugkomen op het tabblad, knop "Nu proberen"); andere fouten = "mislukt" met reden en Weggooien. Wachtrij = rond knopje rechtsonder met teller (blauw bezig, oranje
  wacht op slot, rood mislukt) en een uitklaplijst; springt niets in de kalender. Melding onderaan
  met "Ongedaan maken" voor de laatste wijziging (gaat ook via de wachtrij). Waarschuwing bij sluiten als er nog iets wacht.

## Gemeten (2026-12-16)
- Het bestand heeft de bladen "JAARPLANNING RV" (4 periodes x 12 weken, kolommen B-M, blokken op rij 3, 10, 17, 24) en
  "Checklist". Rijen 7/14/21/28 activiteiten, 8/15/22/29 overleg. Maandagen zijn echte Excel-datums.
- Lezen vanaf de extensiepagina (`credentials: 'include'` met host-permissie) werkt in de echte Chrome (gebruiker, 0.1.0).
- **Schrijven** (gemeten op de echte planning, vanaf de SharePoint-pagina zelf): contextinfo + POST `/$value` met
  If-Match werkt; een testregel in I7 kwam rood in Excel, alle andere cellen bleven gelijk, Excel Online opende het
  bestand normaal (gebruiker gecontroleerd). Ongedaan maken zette alle cellen exact terug (versie 102).
- **Slot:** zolang iemand (ook de gebruiker zelf) het bestand open heeft in Excel Online geeft de PUT **423**
  (`LockedByUser` gevuld). Na sluiten was het slot binnen een minuut weg. Daarom de wachtrij (keuze gebruiker).
  Samenwerken in Excel Online zelf gaat via de sessie van Excel Online; een los bestand vervangen kan dan niet.
- SharePoint werkt bij elke upload zelf `customXml/item3.xml` + `itemProps3.xml` bij en verandert de volgorde in de zip;
  dat is normaal.
- **Gemeten (0.3.0, echte Chrome):** schrijven vanaf de extensiepagina wordt geweigerd (contextinfo 401/403). Opgelost
  met opslaan via een SharePoint-tabblad (lib/tabschrijf.js). Werkt in de echte Chrome (gebruiker bevestigd, 0.4.0).
- **Aanname, niet gemeten:** Graph/Office.js (schrijven in de live Excel-sessie, ook als het bestand open is) kunnen geen
  rood en zwart in één cel zetten. Uitzoeken als de wachtrij in de praktijk te vaak vastzit.
