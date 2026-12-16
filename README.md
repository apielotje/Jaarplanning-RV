# Jaarplanning RV

Chrome-extensie die de jaarplanning van RV (een Excel-bestand op SharePoint) toont als **maandkalender**.
Excel blijft de bron: collega's werken er gewoon in, de extensie leest het bestand alleen.

- Maandweergave met weeknummer, periode, lesweek en thema per week, in de kleuren uit Excel
- Activiteiten op de juiste dag, vaste overleggen in grijs, rode regels uit Excel als **nieuw**
- Klik op een item voor de originele regel en een knop die precies die cel in Excel opent
- Zoeken, alleen nieuwe items, overleggen aan/uit; pijltjestoetsen voor de maand, T voor vandaag

## Installeren

1. Download deze repo (Code → Download ZIP) en pak hem uit, of `git clone`.
2. Ga in Chrome naar `chrome://extensions`, zet **Ontwikkelaarsmodus** aan en kies **Uitgepakte extensie laden**.
   Kies de map met `manifest.json`.
3. Klik op het icoon van Jaarplanning RV. Plak bij Instellingen de link naar het Excel-bestand: open het bestand in
   Excel Online en kopieer het adres uit de adresbalk.

## Privacy

De extensie leest het bestand met je eigen SharePoint-inlog en verandert er niets aan. De link en de laatst opgehaalde
planning blijven in je eigen browser; er gaat niets naar een andere plek dan SharePoint.

## Testen

    node tools/test.js

Deel 2 laadt de extensie in headless Chromium tegen een nagebootste SharePoint en heeft Playwright nodig
(`npm i playwright && npx playwright install chromium` in een andere map, dan `NODE_PATH` naar die `node_modules`).
De tests gebruiken alleen verzonnen data.
