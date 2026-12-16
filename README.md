# Jaarplanning RV

Chrome-extensie die de jaarplanning van RV (een Excel-bestand op SharePoint) toont als **maandkalender**.
Excel blijft de bron: collega's werken er gewoon in, de extensie leest het bestand alleen.

- Maandweergave met weeknummer, periode, lesweek en thema per week, in de kleuren uit Excel
- Activiteiten op de juiste dag, vaste overleggen in grijs, rode regels uit Excel als **nieuw**
- Klik op een item voor de originele regel en een knop die precies die cel in Excel opent
- Zoeken, alleen nieuwe items, overleggen aan/uit; pijltjestoetsen voor de maand, T voor vandaag
- **Weergaven:** Week, Maand, Periode en Schooljaar (knoppen bovenin of de toetsen W, M, P, J). Periode kun je kantelen:
  weken naast elkaar, zoals in Excel. Het weekend kun je uitzetten in de instellingen.
- **Weekkop aanpassen:** klik op het thema of de lesweek (of het potloodje) om bv. Expo of Open dag erbij te zetten.
- **Controle:** het vinkje rechtsboven telt regels met een andere notatie ("Wo-4-11", "9.00", "vrij") of een foute
  datum (dag past niet bij de datum, datum niet in de week). Je ziet per regel oud → nieuw, kiest bij foute data wat
  klopt, en maakt alles in één keer kloppend (één keer ongedaan maken).
- **Labels:** Activiteiten, Vergaderingen, Studentbesprekingen en Nieuw, elk met een eigen kleur. Klik = tonen of
  verbergen, Ctrl+klik = alleen dat label (nog een keer Ctrl+klik = alles weer).
- **Bijwerken:** de extensie kijkt elk uur of er een nieuwe versie op GitHub staat (↑ op het icoon) en werkt zichzelf
  bij via Instellingen > Bijwerken. Kies daar één keer de map waarin de extensie staat.
- **Bewerken:** items toevoegen (knop Nieuw of de + op een dag), wijzigen, verwijderen, rood/zwart maken en verslepen
  naar een andere dag. Nieuwe en gewijzigde regels worden rood in Excel. De extensie past alleen die ene cel aan.

## Bewerken en Excel tegelijk

De extensie schrijft het bestand terug naar SharePoint. Zolang iemand (jij ook) de planning open heeft in Excel Online,
houdt SharePoint het bestand op slot. (Opslaan gaat via een SharePoint-tabblad dat even op de achtergrond opent en
weer sluit; SharePoint staat opslaan vanaf de extensie zelf niet toe.) Je wijziging staat dan alvast in de kalender met ◷ (wacht op Excel) en wordt
vanzelf opgeslagen zodra het bestand weer vrij is. Laat daarvoor het kalendertabblad open. Is er toch iets misgegaan,
dan staat elke eerdere versie in de versiegeschiedenis van het bestand op SharePoint.

## Installeren

1. Download deze repo (Code → Download ZIP) en pak hem uit, of `git clone`.
2. Ga in Chrome naar `chrome://extensions`, zet **Ontwikkelaarsmodus** aan en kies **Uitgepakte extensie laden**.
   Kies de map met `manifest.json`.
3. Klik op het icoon van Jaarplanning RV. Plak bij Instellingen de link naar het Excel-bestand: open het bestand in
   Excel Online en kopieer het adres uit de adresbalk.

## Privacy

De extensie leest en schrijft het bestand met je eigen SharePoint-inlog, en schrijft alleen als jij iets toevoegt of
wijzigt. De link, de laatst opgehaalde planning en de wachtrij blijven in je eigen browser; er gaat niets naar een andere plek dan SharePoint.

## Testen

    node tools/test.js

Deel 2 laadt de extensie in headless Chromium tegen een nagebootste SharePoint en heeft Playwright nodig
(`npm i playwright && npx playwright install chromium` in een andere map, dan `NODE_PATH` naar die `node_modules`).
De tests gebruiken alleen verzonnen data.
