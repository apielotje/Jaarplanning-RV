// Test van Jaarplanning RV. Gebruikt alleen nep-data: een klein xlsx-bestand dat hier wordt gemaakt.
// Nooit echte planning, namen of bestanden in deze repo zetten: hij is openbaar.
//
// Gebruik: node tools/test.js
//   Deel 1 (lezen en uitlezen) draait altijd in Node.
//   Deel 2 laadt de extensie in headless Chromium tegen een nagebootste SharePoint; daarvoor is Playwright nodig
//   (installeer in een tijdelijke map en geef die mee via NODE_PATH). Zonder Playwright wordt deel 2 overgeslagen.
//   SCHERMAFDRUK=<map> bewaart een schermafdruk van de kalender in die map.
'use strict';
const path = require('path');
const zlib = require('zlib');
const fs = require('fs');

const ext = path.resolve(__dirname, '..');
for (const f of ['lib/xlsx.js', 'lib/planning.js', 'lib/bron.js']) require(path.join(ext, f));
const { Xlsx, Planning, Bron } = globalThis;

let fouten = 0, goed = 0;
function check(naam, ok, extra) {
  if (ok) goed++;
  else { fouten++; console.log('  FOUT: ' + naam + (extra !== undefined ? ' -> ' + JSON.stringify(extra) : '')); }
}
const gelijk = (naam, a, b) => check(naam, JSON.stringify(a) === JSON.stringify(b), { kreeg: a, verwacht: b });

/* ---------- nep-xlsx maken ---------- */

function maakZip(bestanden) {
  const delen = [], centraal = [];
  let off = 0;
  for (const [naam, inhoud] of Object.entries(bestanden)) {
    const data = Buffer.from(inhoud, 'utf8'), comp = zlib.deflateRawSync(data), nb = Buffer.from(naam);
    const crc = zlib.crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(8, 8);
    lh.writeUInt32LE(crc, 14); lh.writeUInt32LE(comp.length, 18); lh.writeUInt32LE(data.length, 22); lh.writeUInt16LE(nb.length, 26);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6); ch.writeUInt16LE(8, 10);
    ch.writeUInt32LE(crc, 16); ch.writeUInt32LE(comp.length, 20); ch.writeUInt32LE(data.length, 24); ch.writeUInt16LE(nb.length, 28);
    ch.writeUInt32LE(off, 42);
    delen.push(lh, nb, comp); centraal.push(ch, nb);
    off += 30 + nb.length + comp.length;
  }
  const cd = Buffer.concat(centraal), eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0); eocd.writeUInt16LE(centraal.length / 2, 8); eocd.writeUInt16LE(centraal.length / 2, 10);
  eocd.writeUInt32LE(cd.length, 12); eocd.writeUInt32LE(off, 16);
  return Buffer.concat([...delen, cd, eocd]);
}

const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/* Cellen: ref -> { s (stijl), v: tekst | getal | [[tekst, rood?], ...] } */
function maakXlsx(cellen) {
  const sst = [];
  const si = v => {
    if (typeof v === 'string') return `<si><t xml:space="preserve">${esc(v)}</t></si>`;
    return '<si>' + v.map(([t, rood]) => `<r>${rood ? '<rPr><sz val="8"/><color rgb="FFFF0000"/><rFont val="Arial"/></rPr>' : '<rPr><sz val="8"/><color theme="1"/><rFont val="Arial"/></rPr>'}<t xml:space="preserve">${esc(t)}</t></r>`).join('') + '</si>';
  };
  const rijen = {};
  for (const [ref, c] of Object.entries(cellen)) {
    const r = +/\d+/.exec(ref)[0];
    let x;
    if (typeof c.v === 'number') x = `<c r="${ref}" s="${c.s || 0}"><v>${c.v}</v></c>`;
    else { sst.push(si(c.v)); x = `<c r="${ref}" s="${c.s || 0}" t="s"><v>${sst.length - 1}</v></c>`; }
    (rijen[r] = rijen[r] || []).push(x);
  }
  const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData>${Object.keys(rijen).sort((a, b) => a - b).map(r => `<row r="${r}">${rijen[r].join('')}</row>`).join('')}</sheetData><mergeCells count="1"><mergeCell ref="A3:A6"/></mergeCells></worksheet>`;
  return maakZip({
    '[Content_Types].xml': '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Checklist" sheetId="2" r:id="rId2"/><sheet name="PLANNING &amp; ZO" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="worksheet" Target="/xl/worksheets/sheet2.xml"/><Relationship Id="rId3" Type="theme" Target="theme/theme1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': sheet,
    'xl/worksheets/sheet2.xml': '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Koffieoverleg</t></is></c></row></sheetData></worksheet>',
    'xl/sharedStrings.xml': `<?xml version="1.0" encoding="UTF-8"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sst.length}" uniqueCount="${sst.length}">${sst.join('')}</sst>`,
    'xl/styles.xml': `<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <fonts count="2"><font><sz val="8"/><color theme="1"/><name val="Arial"/></font><font><sz val="8"/><color rgb="FFFF0000"/><name val="Arial"/></font></fonts>
      <fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
        <fill><patternFill patternType="solid"><fgColor theme="8" tint="0.79998168889431442"/><bgColor indexed="64"/></patternFill></fill>
        <fill><patternFill patternType="solid"><fgColor theme="9" tint="0.59999389629810485"/><bgColor indexed="64"/></patternFill></fill>
        <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill></fills>
      <cellXfs count="5"><xf fontId="0" fillId="0"/><xf fontId="0" fillId="2"/><xf fontId="0" fillId="3"/><xf fontId="1" fillId="0"/><xf fontId="0" fillId="4"/></cellXfs></styleSheet>`,
    'xl/theme/theme1.xml': `<?xml version="1.0"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"><a:themeElements><a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme></a:themeElements></a:theme>`,
  });
}

// Nep-planning: twee blokken van drie weken. Alle tekst is verzonnen.
const NEP = {
  B1: { v: 'JAARPLANNING TEST' },
  A3: { v: 'periode 1' },
  B3: { s: 1, v: 'week 35' }, C3: { s: 1, v: 'week 36 ' }, D3: { s: 1, v: 'week 37' },
  B4: { s: 4, v: 46258 }, C4: { s: 4, v: 46265 }, D4: { s: 4, v: 46272 },
  B5: { v: 'lesweek 1' }, C5: { v: 'lesweek 2' }, D5: { v: 'lesweek 3' },
  B6: { v: 'voorbereiding' }, C6: { v: [['Zomer & ', false], ['Ballonfeest', true]] },
  B7: { v: [['ma 24-8 11:15 Koffie met de buren\n13:00 Fietsenstalling\n\ndi 25-8 15:00-16:00 Taartproeverij\nKeukenploeg\nwo 26-8 09:00 Plantjes water geven\n', false], ['do 27-8 Vliegerdag', true]] },
  C7: { v: 'Formulier invullen (1 okt)\nma 31-08 of di 01-09 Pizzacursus\nWo-2-9 schaakles\ngroep B' },
  D7: { s: 3, v: 'vrij 11-9 Bootjesdag\nzo 20-9 Te laat' },
  B8: { v: 'di Koffieoverleg\ndo Lunchoverleg' },
  C8: { s: 3, v: 'di geen Koffieoverleg' },
  D8: { v: [['wo 9-9 14:00\n', false], ['Puzzeluur', true]] },
  A10: { v: 'periode 2' },
  B10: { s: 2, v: 'week 52' }, C10: { s: 2, v: 'week 53' }, D10: { s: 1, v: 'week 01' },
  B11: { s: 2, v: 46377 }, C11: { s: 2, v: 46384 }, D11: { s: 4, v: '4-1-2027' },
  B13: { s: 2, v: 'Kerstvakantie' }, C13: { s: 2, v: 'Kerstvakantie' },
  C14: { v: 'Wo 25 schaakles' },
  D14: { v: 'MA-brede sportdag\nma 4-1 en di 5-1 Klusdag\ndi 5-1 20-21 Bordspellenavond\ndi,wo,do\nProeverij\nWo 6 januari Sneeuwdag\nvr 8-1 t/m zo 10-1 Kampeertrip' },
};

/* ---------- deel 1: lezen ---------- */

async function deel1() {
  console.log('Deel 1: xlsx lezen en planning uitlezen');
  const buf = maakXlsx(NEP);
  const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);

  // kleuren zoals Excel (gemeten waarden uit Excel Online: thema 8 + 0.8 = DEEBF7, thema 9 + 0.6 = C5E0B4)
  gelijk('tint thema 8', Xlsx.metTint('5B9BD5', 0.79998168889431442), 'DEEBF7');
  gelijk('tint thema 9', Xlsx.metTint('70AD47', 0.59999389629810485), 'C5E0B4');
  gelijk('kolomletters', [Xlsx.kolomLetters(1), Xlsx.kolomLetters(13), Xlsx.kolomLetters(28), Xlsx.kolomNr('AB')], ['A', 'M', 'AB', 28]);
  gelijk('serie naar datum', Xlsx.serieNaarDatum(46258), '2026-08-24');

  const p = await Planning.leesBestand(ab);
  gelijk('blad gekozen (niet Checklist)', p.blad, 'PLANNING & ZO');
  gelijk('aantal weken', p.weken.length, 6);
  gelijk('periodes', p.periodes.map(x => x.naam + ':' + x.weken.length), ['periode 1:3', 'periode 2:3']);
  gelijk('geen problemen', p.problemen, []);
  const w = id => p.weken.find(x => x.id === id);
  gelijk('week 35 (kleur van de weekkop als het thema geen kleur heeft)', [w('2026-08-24').nr, w('2026-08-24').lesweek, w('2026-08-24').kleur], [35, 'lesweek 1', 'DEEBF7']);
  gelijk('thema met rood', [w('2026-08-31').thema, w('2026-08-31').themaNieuw], ['Zomer & Ballonfeest', true]);
  gelijk('thema per stuk rood', w('2026-08-31').themaStukken, [{ t: 'Zomer & ', nieuw: false }, { t: 'Ballonfeest', nieuw: true }]);
  gelijk('vakantiekleur', w('2026-12-21').kleur, 'C5E0B4');
  gelijk('datum als tekst in de cel', w('2027-01-04') && w('2027-01-04').nr, 1);

  const zoek = (cel, stuk) => p.items.find(i => i.bron.cel === cel && i.origineel.includes(stuk));
  const kort = i => i && { d: i.datums, t: i.tijd, ti: i.titel, n: i.nieuw, w: i.heleWeek, s: i.soort, r: i.bron.regels, l: i.let_op };

  gelijk('datum + tijd', kort(zoek('B7', 'Koffie met')), { d: ['2026-08-24'], t: '11:15', ti: 'Koffie met de buren', n: false, w: false, s: 'activiteit', r: [0], l: [] });
  gelijk('alleen tijd: zelfde dag als erboven', kort(zoek('B7', 'Fietsenstalling')), { d: ['2026-08-24'], t: '13:00', ti: 'Fietsenstalling', n: false, w: false, s: 'activiteit', r: [1], l: [] });
  gelijk('tijdvak + vervolgregel', kort(zoek('B7', 'Taartproeverij')), { d: ['2026-08-25'], t: '15:00-16:00', ti: 'Taartproeverij Keukenploeg', n: false, w: false, s: 'activiteit', r: [3, 4], l: [] });
  gelijk('rode regel = nieuw', kort(zoek('B7', 'Vliegerdag')), { d: ['2026-08-27'], t: null, ti: 'Vliegerdag', n: true, w: false, s: 'activiteit', r: [6], l: [] });
  gelijk('zonder datum = hele week', kort(zoek('C7', 'Formulier')), { d: [], t: null, ti: 'Formulier invullen (1 okt)', n: false, w: true, s: 'activiteit', r: [0], l: [] });
  gelijk('twee datums met "of"', zoek('C7', 'Pizzacursus').datums, ['2026-08-31', '2026-09-01']);
  gelijk('"Wo-2-9" + vervolg', kort(zoek('C7', 'schaakles')), { d: ['2026-09-02'], t: null, ti: 'schaakles groep B', n: false, w: false, s: 'activiteit', r: [2, 3], l: [] });
  gelijk('"vrij" en rode letterkleur van de cel', kort(zoek('D7', 'Bootjesdag')), { d: ['2026-09-11'], t: null, ti: 'Bootjesdag', n: true, w: false, s: 'activiteit', r: [0], l: [] });
  gelijk('datum buiten de week', zoek('D7', 'Te laat').let_op, ['datum valt niet in deze week']);
  gelijk('overleg met alleen dagnaam', [kort(zoek('B8', 'Koffieov')).d, kort(zoek('B8', 'Lunchov')).d, zoek('B8', 'Koffieov').soort], [['2026-08-25'], ['2026-08-27'], 'overleg']);
  gelijk('regel met alleen datum + tijd hoort bij de (rode) titel eronder', kort(zoek('D8', '14:00')), { d: ['2026-09-09'], t: '14:00', ti: 'Puzzeluur', n: true, w: false, s: 'overleg', r: [0, 1], l: [] });
  gelijk('dagnummer valt niet in de week', kort(zoek('C14', 'Wo 25')), { d: ['2026-12-30'], t: null, ti: 'schaakles', n: false, w: false, s: 'activiteit', r: [0], l: ['datum valt niet in deze week'] });
  gelijk('"MA-brede" is geen maandag', zoek('D14', 'MA-brede').heleWeek, true);
  gelijk('"en": twee dagen', zoek('D14', 'Klusdag').datums, ['2027-01-04', '2027-01-05']);
  gelijk('uren "20-21" zijn geen datum', [zoek('D14', 'Bordspellenavond').datums, zoek('D14', 'Bordspellenavond').tijd], [['2027-01-05'], '20-21']);
  gelijk('"di,wo,do" + titel eronder', [zoek('D14', 'di,wo,do').datums, zoek('D14', 'di,wo,do').titel], [['2027-01-05', '2027-01-06', '2027-01-07'], 'Proeverij']);
  gelijk('dagnummer + maandnaam', zoek('D14', 'januari').datums, ['2027-01-06']);
  gelijk('t/m = reeks', zoek('D14', 'Kampeertrip').datums, ['2027-01-08', '2027-01-09', '2027-01-10']);
  check('elke regel heeft een bron', p.items.every(i => /^[A-Z]+\d+$/.test(i.bron.cel) && i.bron.regels.length));

  // links
  const fake = 'https://voorbeeld.sharepoint.com/:x:/r/teams/Team/_layouts/15/Doc.aspx?sourcedoc=%7B11111111-2222-3333-4444-555555555555%7D&file=Planning.xlsx&action=default';
  gelijk('link Doc.aspx', Bron.leesLink(fake), { site: 'https://voorbeeld.sharepoint.com/teams/Team', id: '11111111-2222-3333-4444-555555555555', naam: 'Planning.xlsx' });
  gelijk('directe link', Bron.leesLink('https://voorbeeld.sharepoint.com/sites/X/Gedeelde%20documenten/map/plan.xlsx'), { site: 'https://voorbeeld.sharepoint.com/sites/X', pad: '/sites/X/Gedeelde documenten/map/plan.xlsx', naam: 'plan.xlsx' });
  gelijk('geen SharePoint', [Bron.leesLink('https://example.com/a.xlsx'), Bron.leesLink('geen link')], [null, null]);
  check('excel-link naar cel', Bron.excelLink(Bron.leesLink(fake), "PLAN 'X'", 'C7').endsWith('&activeCell=' + encodeURIComponent("'PLAN ''X'''!C7")));

  // foutgevallen
  let fout = null;
  try { await Planning.leesBestand(new TextEncoder().encode('<html>inloggen</html>').buffer); } catch (e) { fout = e.message; }
  gelijk('html in plaats van xlsx', fout, 'GEEN_ZIP');
  return buf;
}

/* ---------- deel 2: de extensie in Chromium ---------- */

async function deel2(xlsx) {
  let chromium;
  try { ({ chromium } = require('playwright')); } catch {
    console.log('Deel 2 OVERGESLAGEN: Playwright niet gevonden (zet NODE_PATH naar een map met playwright).');
    return;
  }
  console.log('Deel 2: extensie in headless Chromium tegen een nagebootste SharePoint');
  const ctx = await chromium.launchPersistentContext('', {
    headless: true, channel: 'chromium', viewport: { width: 1500, height: 950 },
    args: [`--disable-extensions-except=${ext}`, `--load-extension=${ext}`],
  });
  try {
    let modus = 'goed';
    const verzoeken = [];
    await ctx.route('https://voorbeeld.sharepoint.com/**', r => {
      const url = r.request().url();
      verzoeken.push(url);
      if (modus === 'inlog') return r.fulfill({ status: 200, contentType: 'text/html', body: '<html>Aanmelden</html>' });
      if (url.includes('/$value')) return r.fulfill({ status: 200, contentType: 'application/octet-stream', body: xlsx });
      return r.fulfill({ status: 200, contentType: 'application/json;odata=nometadata', body: JSON.stringify({ Name: 'Planning.xlsx', TimeLastModified: '2026-08-20T10:00:00Z', ETag: '"{x},1"' }) });
    });
    // Alles wat niet nagebootst is, mag niet het internet op
    await ctx.route(u => !/^https:\/\/voorbeeld\.sharepoint\.com\//.test(u.href) && /^https?:/.test(u.href), r => { verzoeken.push('GEBLOKKEERD ' + r.request().url()); r.abort(); });

    let [sw] = ctx.serviceWorkers();
    if (!sw) sw = await ctx.waitForEvent('serviceworker');
    const id = new URL(sw.url()).host;
    const page = await ctx.newPage();
    const consoleFouten = [];
    page.on('pageerror', e => consoleFouten.push(String(e)));
    page.on('console', m => { if (m.type() === 'error' && !/Jaarplanning RV/.test(m.text())) consoleFouten.push(m.text()); });

    // Eerste keer: geen link -> instellingen open
    await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
    await page.waitForSelector('#instellingen[open]');
    check('instellingen open zonder link', true);
    await page.fill('#link', 'https://example.com/a.xlsx');
    await page.click('#instellingenForm button[type=submit]');
    check('foute link geweigerd', await page.isVisible('#linkFout'));
    await page.fill('#link', 'https://voorbeeld.sharepoint.com/:x:/r/teams/Team/_layouts/15/Doc.aspx?sourcedoc=%7B11111111-2222-3333-4444-555555555555%7D&file=Planning.xlsx&action=default&mobileredirect=true&share=GEHEIM');
    await page.click('#instellingenForm button[type=submit]');
    await page.waitForSelector('.item');
    const opgeslagen = await page.evaluate(() => chrome.storage.local.get('bron').then(x => x.bron.link));
    check('link opgeschoond en lokaal bewaard', !/share=|file=|mobileredirect/.test(opgeslagen) && opgeslagen.includes('sourcedoc=%7B11111111'), opgeslagen);
    check('niets in storage.sync', Object.keys(await page.evaluate(() => chrome.storage.sync.get(null))).length === 0);

    gelijk('maandtitel', (await page.textContent('#maand')).trim(), 'augustus 2026');
    const opening = page.locator('.item', { hasText: 'Vliegerdag' });
    gelijk('rood item heeft klasse nieuw', await opening.getAttribute('class'), 'item activiteit nieuw');
    gelijk('alleen het rode stuk van het thema is rood', await page.locator('.thema .nieuw').allTextContents(), ['Ballonfeest']);
    check('week 35 in de weekkolom', await page.locator('.cel.week', { hasText: 'Week 35' }).count() === 1);
    check('ophalen met inlog-cookies van SharePoint (GetFileById)', verzoeken.some(u => u.includes("GetFileById('11111111-2222-3333-4444-555555555555')/$value")));
    check('niets anders het internet op', !verzoeken.some(u => u.startsWith('GEBLOKKEERD')), verzoeken.filter(u => u.startsWith('GEBLOKKEERD')));

    // Details
    await opening.click();
    await page.waitForSelector('#details:not([hidden])');
    const href = await page.getAttribute('#details a.knop', 'href');
    check('link naar de cel in Excel', href.includes('activeCell=') && href.includes(encodeURIComponent('!B7')), href);
    gelijk('details tonen cel en regel', (await page.textContent('#details dl')).includes('Cel B7, regel 7'), true);
    await page.keyboard.press('Escape');
    check('details dicht met Escape', await page.isHidden('#details'));

    // Overleggen uit, alleen nieuw
    const voor = await page.locator('.item.overleg').count();
    await page.click('#toonOverleg');
    check('overleggen verbergen', voor > 0 && await page.locator('.item.overleg').count() === 0, voor);
    await page.click('#toonOverleg');
    await page.click('#alleenNieuw');
    check('alleen nieuw', await page.locator('.item:not(.nieuw)').count() === 0 && await page.locator('.item.nieuw').count() > 0);
    await page.click('#alleenNieuw');

    // Volgende maand met de pijltjestoets; zoeken
    await page.keyboard.press('ArrowRight');
    gelijk('volgende maand', (await page.textContent('#maand')).trim(), 'september 2026');
    check('pizzacursus staat op 1 september', await page.locator('.cel.dag:not(.buiten)', { hasText: 'Pizzacursus' }).count() >= 1);
    await page.fill('#zoek', 'bootjes');
    gelijk('zoeken markeert', await page.locator('.item.treffer').count(), 1);
    await page.fill('#zoek', '');

    if (process.env.SCHERMAFDRUK) {
      await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
      await page.waitForSelector('.item');
      await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'kalender-test.png') });
    }

    // Niet ingelogd: melding, oude versie blijft staan
    modus = 'inlog';
    await page.click('#vernieuw');
    await page.waitForSelector('#melding:not([hidden])');
    check('melding bij geen inlog', (await page.textContent('#melding')).includes('[INLOG]'), await page.textContent('#melding'));
    check('oude versie blijft zichtbaar', await page.locator('.item').count() > 0);

    gelijk('geen fouten in de console', consoleFouten, []);
  } finally {
    await ctx.close();
  }
}

(async () => {
  try {
    const xlsx = await deel1();
    await deel2(xlsx);
  } catch (e) {
    fouten++;
    console.log('  FOUT: ' + (e && e.stack || e));
  }
  console.log(`\n${goed} goed, ${fouten} fout`);
  process.exit(fouten ? 1 : 0);
})();
