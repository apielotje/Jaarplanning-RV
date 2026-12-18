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
for (const f of ['lib/xlsx.js', 'lib/checklist.js', 'lib/planning.js', 'lib/bron.js', 'lib/bewerk.js', 'lib/opslaan.js', 'lib/controle.js']) require(path.join(ext, f));
const { Xlsx, Planning, Bron, Bewerk, Opslaan, Checklist } = globalThis;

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
    'xl/worksheets/sheet2.xml': '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Koffieoverleg</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Pizzacursus voor iedereen</t></is></c><c r="B2" t="inlineStr"><is><t>sep</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>Kerstpakketten bestellen</t></is></c></row><row r="4"><c r="A4" t="inlineStr"><is><t>Vliegers kopen</t></is></c><c r="B4" t="b"><v>1</v></c></row><row r="5"><c r="A5" t="inlineStr"><is><t>✓ Taart bestellen</t></is></c><c r="B5" t="inlineStr"><is><t>okt</t></is></c></row><row r="6"><c r="A6" t="inlineStr"><is><t>Bootjes huren</t></is></c><c r="B6" t="inlineStr"><is><t>☐</t></is></c></row></sheetData></worksheet>',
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
  gelijk('checklist gelezen', p.checklist && [p.checklist.blad, p.checklist.punten.map(x => x.tekst)], ['Checklist', ['Koffieoverleg', 'Pizzacursus voor iedereen · sep', 'Kerstpakketten bestellen', 'Vliegers kopen', 'Taart bestellen · okt', 'Bootjes huren']]);
  gelijk('checklist vinkjes uit Excel', p.checklist.punten.map(x => [x.vink, x.vinkCel]), [[null, null], [null, null], [null, null], [true, 'B4'], [true, 'A5'], [false, 'B6']]);
  const adv = t => Checklist.advies(p.checklist.punten.find(x => x.tekst.startsWith(t)), p.items).map(a => a.item.titel);
  check('checklist advies: gevonden', adv('Pizza').includes('Pizzacursus') && adv('Koffie').some(t => /Koffieoverleg/.test(t)), [adv('Pizza'), adv('Koffie')]);
  gelijk('checklist advies: niet gevonden', adv('Kerst'), []);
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

/* ---------- deel 1b: bewerken ---------- */

const alsAb = b => (b instanceof ArrayBuffer ? b : b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength));

/* Alle cellen als tekst + kleur per stuk, om te zien wat er buiten de bewerkte cel veranderd is. */
async function celKaart(ab) {
  const wb = await Xlsx.leesWerkboek(ab);
  const uit = {};
  for (const naam of wb.bladen) {
    const b = await wb.blad(naam);
    for (const c of Object.values(b.cellen)) uit[naam + '!' + c.ref] = JSON.stringify([c.stukken, c.vul, c.getal]);
  }
  return uit;
}
async function verschil(a, b) {
  const x = await celKaart(a), y = await celKaart(b);
  return [...new Set([...Object.keys(x), ...Object.keys(y)])].filter(k => x[k] !== y[k]).sort();
}

async function deel1b(xlsx) {
  console.log('Deel 1b: bewerken');
  const ab = alsAb(xlsx);
  const p0 = await Planning.leesBestand(ab);
  const zoekIn = (p, stuk) => p.items.find(i => i.origineel.includes(stuk));

  // regeltekst zoals collega's schrijven
  gelijk('regeltekst activiteit', Bewerk.regelTekst({ titel: ' Taart  eten ', datum: '2026-08-26', tijd: '10.00', soort: 'activiteit' }), 'wo 26-8 10:00 Taart eten');
  gelijk('regeltekst overleg', Bewerk.regelTekst({ titel: 'Koffieoverleg', datum: '2026-08-25', soort: 'overleg' }), 'di Koffieoverleg');
  gelijk('regeltekst reeks', Bewerk.regelTekst({ titel: 'Kamp', datum: '2026-08-26', tot: '2026-08-28', soort: 'activiteit' }), 'wo 26-8 t/m vr 28-8 Kamp');
  gelijk('regeltekst hele week', Bewerk.regelTekst({ titel: 'Formulier', heleWeek: true }), 'Formulier');
  let fout = null; try { Bewerk.regelTekst({ titel: 'x', datum: '2026-08-26', tijd: 'morgen' }); } catch (e) { fout = e.code; }
  gelijk('foute tijd geweigerd', fout, 'INVOER');

  // 1. toevoegen tussen bestaande regels, rood
  let doc = await Bewerk.open(ab, p0.blad);
  const r1 = Bewerk.voegToe(doc, p0, { titel: 'Taart eten', datum: '2026-08-26', tijd: '10:00', soort: 'activiteit', rood: true });
  let b1 = await doc.bouw();
  let p1 = await Planning.leesBestand(b1);
  gelijk('toegevoegd in de goede cel', r1.cel, 'B7');
  const taart = zoekIn(p1, 'Taart eten');
  gelijk('nieuw item gelezen', taart && [taart.datums, taart.tijd, taart.titel, taart.nieuw], [['2026-08-26'], '10:00', 'Taart eten', true]);
  gelijk('na de regel van dezelfde dag', taart.bron.regels, [6]);
  gelijk('alleen B7 veranderd', await verschil(ab, b1), ['PLANNING & ZO!B7']);
  gelijk('andere items in B7 hetzelfde', p1.items.filter(i => i.bron.cel === 'B7' && i !== taart).map(i => [i.datums, i.titel, i.nieuw]), p0.items.filter(i => i.bron.cel === 'B7').map(i => [i.datums, i.titel, i.nieuw]));
  const zip1 = await Xlsx.unzip(b1), zip0 = await Xlsx.unzip(ab);
  check('andere bestanden in de zip onveranderd', (await Promise.all(zip0.namen.filter(n => !/sheet1|sharedStrings/.test(n)).map(async n => (await zip0.tekst(n)) === (await zip1.tekst(n))))).every(Boolean));
  gelijk('zelfde bestanden in dezelfde volgorde', zip1.namen, zip0.namen);

  // 1b. weekkop: thema (rood per stuk blijft bij een ongewijzigde regel) en lesweek
  {
    const wk = (p, id) => p.weken.find(x => x.id === id);
    let d = await Bewerk.open(ab, p0.blad);
    const rk = Bewerk.kop(d, p0, '2026-08-31', { thema: 'Zomer & Ballonfeest\nExpo', lesweek: 'lesweek 2', rood: true });
    const bk = await d.bouw();
    const pk = await Planning.leesBestand(bk);
    gelijk('kop: alleen de themacel aangepast', [rk.cellen, await verschil(ab, bk)], [['C6'], ['PLANNING & ZO!C6']]);
    gelijk('kop: nieuwe regel rood, oude regel houdt zijn stukken', wk(pk, '2026-08-31').themaStukken,
      [{ t: 'Zomer & ', nieuw: false }, { t: 'Ballonfeest\nExpo', nieuw: true }]); // aangrenzende rode stukken worden één stuk
    gelijk('kop: items onveranderd', pk.items.map(i => i.id + i.origineel + i.nieuw), p0.items.map(i => i.id + i.origineel + i.nieuw));
    d = await Bewerk.open(ab, p0.blad);
    Bewerk.kop(d, p0, '2026-08-31', { thema: 'Zomer & Ballonfeest', lesweek: 'lesweek 2', rood: false });
    const pz = await Planning.leesBestand(await d.bouw());
    gelijk('kop: rood uit = thema zwart, tekst gelijk', [wk(pz, '2026-08-31').thema, wk(pz, '2026-08-31').themaNieuw], ['Zomer & Ballonfeest', false]);
    d = await Bewerk.open(ab, p0.blad);
    const rl = Bewerk.kop(d, p0, '2026-08-24', { thema: 'voorbereiding', lesweek: 'lesweek 1b', rood: false });
    const pl = await Planning.leesBestand(await d.bouw());
    gelijk('kop: lesweek aangepast, thema niet aangeraakt', [rl.cellen, wk(pl, '2026-08-24').lesweek], [['B5'], 'lesweek 1b']);
    d = await Bewerk.open(ab, p0.blad);
    Bewerk.kop(d, p0, '2026-08-24', { thema: '', rood: true });
    gelijk('kop: thema leegmaken', wk(await Planning.leesBestand(await d.bouw()), '2026-08-24').thema, '');
  }

  // 1c. controle: notatie en foute datums
  {
    const vs = Controle.zoek(p0);
    const not = Object.fromEntries(vs.filter(v => v.soort === 'notatie').map(v => [v.oud, v.nieuw]));
    gelijk('controle: notatie-voorstellen', not, {
      'ma 31-08 of di 01-09 Pizzacursus': 'ma 31-8 of di 1-9 Pizzacursus',
      'Wo-2-9 schaakles': 'wo 2-9 schaakles',
      'vrij 11-9 Bootjesdag': 'vr 11-9 Bootjesdag',
      'Wo 6 januari Sneeuwdag': 'wo 6-1 Sneeuwdag',
    });
    gelijk('controle: foute datums met keuze "dag klopt"', vs.filter(v => v.soort === 'fout').map(v => [v.oud, v.keuzes.map(k => [k.keuze, k.nieuw])]).sort(),
      [['Wo 25 schaakles', [['dag', 'wo 30-12 schaakles']]], ['zo 20-9 Te laat', [['dag', 'zo 13-9 Te laat']]]]);
    gelijk('controle: los voorbeeld dag past niet', Controle.voorstelVoor('do 4-11 Fout', '2026-11-02').keuzes.map(k => k.nieuw), ['wo 4-11 Fout', 'do 5-11 Fout']);
    gelijk('controle: "of" en "en" blijven, spaties niet gemeld', [Controle.voorstelVoor('ma 2-11 en di 3-11 Iets', '2026-11-02'), Controle.voorstelVoor('di Koffie  overleg', '2026-11-02'), Controle.voorstelVoor('MA-brede sportdag', '2026-11-02')], [null, null, null]);
    gelijk('controle: tijd met punt en spatie', Controle.voorstelVoor('vrij 6-11 9.00- 13.00 Kamp', '2026-11-02').nieuw, 'vr 6-11 9:00-13:00 Kamp');
    gelijk('opmaak blijft per stuk', Bewerk.vervangTekst([{ t: 'Wo-2-9 ', rpr: 'Z' }, { t: 'schaakles', rpr: 'R' }], 'wo 2-9 schaakles'), [{ t: 'wo 2-9 ', rpr: 'Z' }, { t: 'schaakles', rpr: 'R' }]);

    const lijst = vs.filter(v => v.soort !== 'melding').map(v => ({ id: v.id, cel: v.cel, nr: v.nr, oud: v.oud, week: v.week.id, soort: v.item.soort,
      nieuw: v.soort === 'notatie' ? v.nieuw : v.keuzes[0].nieuw, datums: v.soort === 'fout' ? v.keuzes[0].datums : undefined }));
    let d = await Bewerk.open(ab, p0.blad);
    const rc = Bewerk.herschrijf(d, p0, lijst);
    const bc = await d.bouw();
    const pc = await Planning.leesBestand(bc);
    gelijk('controle: alleen C7 en D7 veranderd', [rc.cellen.sort(), rc.overgeslagen, await verschil(ab, bc)], [['C14', 'C7', 'D14', 'D7'], 0, ['PLANNING & ZO!C14', 'PLANNING & ZO!C7', 'PLANNING & ZO!D14', 'PLANNING & ZO!D7']]);
    const sig = it => JSON.stringify([it.id, it.tijd, it.titel, it.nieuw, it.heleWeek, it.bron.regels]);
    gelijk('controle: items gelijk behalve de tekst', pc.items.map(sig), p0.items.map(sig));
    gelijk('controle: foute datum nu goed', [zoekIn(pc, 'Te laat').datums, zoekIn(pc, 'Te laat').let_op], [['2026-09-13'], []]);
    gelijk('controle: daarna niets meer te doen', Controle.zoek(pc).filter(v => v.soort !== 'melding').length, 0);
    gelijk('controle: schaakles houdt tweede regel', zoekIn(pc, 'schaakles').origineel, 'wo 2-9 schaakles\ngroep B');
    d = await Bewerk.open(ab, p0.blad);
    let fc = null; try { Bewerk.herschrijf(d, p0, [{ ...lijst[0], oud: 'bestaat niet' }]); } catch (e) { fc = e.code; }
    gelijk('controle: veranderde regel wordt niet aangeraakt', fc, 'VERANDERD');
  }

  // 2. hele week bovenaan een cel waar al een weekitem staat: mag niet aan elkaar plakken
  doc = await Bewerk.open(ab, p0.blad);
  Bewerk.voegToe(doc, p0, { titel: 'Rooster maken', heleWeek: true, week: '2026-08-31', soort: 'activiteit', rood: false });
  let p2 = await Planning.leesBestand(await doc.bouw());
  gelijk('weekitem los', [zoekIn(p2, 'Rooster maken').titel, zoekIn(p2, 'Formulier').titel], ['Rooster maken', 'Formulier invullen (1 okt)']);

  // 3. cel die niet bestaat (B14) en rij die niet bestaat (rij 15)
  doc = await Bewerk.open(ab, p0.blad);
  Bewerk.voegToe(doc, p0, { titel: 'Sneeuwballen', datum: '2026-12-22', soort: 'activiteit', rood: true });
  Bewerk.voegToe(doc, p0, { titel: 'Oliebollenoverleg', datum: '2026-12-29', soort: 'overleg', rood: false });
  const b3 = await doc.bouw();
  const p3 = await Planning.leesBestand(b3);
  gelijk('nieuwe cel B14', [zoekIn(p3, 'Sneeuwballen').bron.cel, zoekIn(p3, 'Sneeuwballen').datums], ['B14', ['2026-12-22']]);
  gelijk('nieuwe rij 15', [zoekIn(p3, 'Oliebollen').bron.cel, zoekIn(p3, 'Oliebollen').datums, zoekIn(p3, 'Oliebollen').soort], ['C15', ['2026-12-29'], 'overleg']);
  const sheet3 = await (await Xlsx.unzip(b3)).tekst('xl/worksheets/sheet1.xml');
  check('rijen en cellen op volgorde', /<row r="14"><c r="B14"[^>]*>.*?<\/c><c r="C14"/.test(sheet3) && /<\/row><row r="15"><c r="C15"/.test(sheet3), sheet3.slice(sheet3.indexOf('<row r="14"'), sheet3.indexOf('<row r="14"') + 200));

  // 4. weghalen (item over twee regels), kleur, wijzigen naar een andere week
  doc = await Bewerk.open(ab, p0.blad);
  Bewerk.verwijder(doc, p0, zoekIn(p0, 'Taartproeverij'));
  Bewerk.kleur(doc, p0, zoekIn(p0, 'Vliegerdag'), false);
  Bewerk.wijzig(doc, p0, zoekIn(p0, 'Koffie met'), { ...Bewerk.waardenVan(zoekIn(p0, 'Koffie met')), datum: '2026-09-08', rood: true });
  const b4 = await doc.bouw();
  const p4 = await Planning.leesBestand(b4);
  check('weggehaald', !zoekIn(p4, 'Taartproeverij') && !zoekIn(p4, 'Keukenploeg'));
  gelijk('zwart gemaakt', zoekIn(p4, 'Vliegerdag').nieuw, false);
  gelijk('verplaatst naar andere week, rood', [zoekIn(p4, 'Koffie met').bron.cel, zoekIn(p4, 'Koffie met').datums, zoekIn(p4, 'Koffie met').tijd, zoekIn(p4, 'Koffie met').nieuw], ['D7', ['2026-09-08'], '11:15', true]);
  gelijk('fietsenstalling houdt zijn dag (tijd-regel)', zoekIn(p4, 'Fietsenstalling').datums, ['2026-08-24']);
  gelijk('alleen B7 en D7 veranderd', await verschil(ab, b4), ['PLANNING & ZO!B7', 'PLANNING & ZO!D7']);

  // 5. item intussen veranderd in Excel
  doc = await Bewerk.open(ab, p0.blad);
  fout = null;
  try { Bewerk.verwijder(doc, p0, { ...zoekIn(p0, 'Vliegerdag'), origineel: 'do 27-8 Iets anders' }); } catch (e) { fout = e.code; }
  gelijk('veranderd item niet aangeraakt', fout, 'VERANDERD');
  // regel is verschoven (iemand zette er een regel boven): op tekst toch gevonden
  doc = await Bewerk.open(b1 instanceof ArrayBuffer ? b1 : alsAb(b1), p0.blad);
  Bewerk.verwijder(doc, p0, zoekIn(p0, 'Vliegerdag'));
  check('verschoven regel op tekst gevonden', !zoekIn(await Planning.leesBestand(await doc.bouw()), 'Vliegerdag'));

  // 5b. bulk: meerdere items tegelijk weghalen (ook in dezelfde cel) en zwart/rood maken
  doc = await Bewerk.open(ab, p0.blad);
  const bw = ['Koffie met', 'Taartproeverij', 'Plantjes', 'Pizzacursus'].map(t => zoekIn(p0, t));
  const rb = Bewerk.bulk(doc, p0, bw, 'verwijderen');
  const pb = await Planning.leesBestand(await doc.bouw());
  gelijk('bulk weghalen: cellen', [rb.cellen.sort(), rb.overgeslagen], [['B7', 'C7'], 0]);
  check('bulk weghalen: weg', bw.every(it => !zoekIn(pb, it.titel)));
  gelijk('bulk weghalen: rest blijft', [zoekIn(pb, 'Fietsenstalling').datums, zoekIn(pb, 'Vliegerdag').datums, zoekIn(pb, 'schaakles').datums], [['2026-08-24'], ['2026-08-27'], ['2026-09-02']]);
  doc = await Bewerk.open(ab, p0.blad);
  const rk = Bewerk.bulk(doc, p0, [zoekIn(p0, 'Vliegerdag'), zoekIn(p0, 'Bootjesdag'), zoekIn(p0, 'Puzzeluur')], 'kleur', false);
  const pk = await Planning.leesBestand(await doc.bouw());
  gelijk('bulk zwart', [rk.overgeslagen, zoekIn(pk, 'Vliegerdag').nieuw, zoekIn(pk, 'Bootjesdag').nieuw, zoekIn(pk, 'Puzzeluur').nieuw], [0, false, false, false]);
  doc = await Bewerk.open(ab, p0.blad);
  const rr = Bewerk.bulk(doc, p0, [zoekIn(p0, 'Koffie met'), { ...zoekIn(p0, 'Pizzacursus'), origineel: 'bestaat niet' }], 'kleur', true);
  const pr = await Planning.leesBestand(await doc.bouw());
  gelijk('bulk: veranderde cel overgeslagen, de rest wel', [rr.cellen, rr.overgeslagen, zoekIn(pr, 'Koffie met').nieuw], [['B7'], 1, true]);
  fout = null;
  doc = await Bewerk.open(ab, p0.blad);
  try { Bewerk.bulk(doc, p0, [{ ...zoekIn(p0, 'Pizzacursus'), origineel: 'bestaat niet' }], 'verwijderen'); } catch (e) { fout = e.code; }
  gelijk('bulk: niets gelukt = fout', fout, 'VERANDERD');

  // 6. opslaan met nagebootste SharePoint: eerst iemand anders tussendoor (412), dan goed; daarna ongedaan maken
  let bestand = ab, versie = 1, eersteKeer = true, digestGevraagd = 0;
  const bron = Bron.leesLink('https://voorbeeld.sharepoint.com/:x:/r/teams/Team/_layouts/15/Doc.aspx?sourcedoc=%7B11111111-2222-3333-4444-555555555555%7D');
  const nepFetch = async (url, init = {}) => {
    const antwoord = (status, body, type) => new Response(body, { status, headers: { 'content-type': type || 'application/json' } });
    if (url.endsWith('/_api/contextinfo')) { digestGevraagd++; return antwoord(200, JSON.stringify({ FormDigestValue: 'digest' })); }
    if (url.endsWith('/$value') && init.method === 'POST') {
      if (init.headers['X-HTTP-Method'] !== 'PUT' || init.headers['X-RequestDigest'] !== 'digest') return antwoord(400, '');
      if (init.headers['If-Match'] !== `"v${versie}"`) return antwoord(412, '');
      if (eersteKeer) { eersteKeer = false; versie++; return antwoord(412, ''); } // collega sloeg net op
      bestand = alsAb(Buffer.from(init.body)); versie++;
      return antwoord(204, null);
    }
    if (url.endsWith('/$value')) return antwoord(200, bestand, 'application/octet-stream');
    return antwoord(200, JSON.stringify({ ETag: `"v${versie}"`, TimeLastModified: '2026-08-20T10:00:00Z' }));
  };
  const uit = await Opslaan.voerUit(bron, (d, p) => Bewerk.voegToe(d, p, { titel: 'Taart eten', datum: '2026-08-26', soort: 'activiteit', rood: true }), { fetch: nepFetch });
  gelijk('opgeslagen na een conflict', [versie, digestGevraagd, !!zoekIn(await Planning.leesBestand(bestand), 'Taart eten')], [3, 2, true]);
  gelijk('ongedaan-maken-info', uit.cellen, ['B7']);
  await Opslaan.voerUit(bron, Opslaan.terugBewerking(uit.terug), { fetch: nepFetch });
  gelijk('ongedaan gemaakt: zelfde cellen als eerst', await verschil(ab, bestand), []);
  fout = null;
  try { await Opslaan.voerUit(bron, Opslaan.terugBewerking(uit.terug), { fetch: nepFetch }); } catch (e) { fout = e.code; }
  gelijk('twee keer ongedaan maken kan niet', fout, 'VERANDERD');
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
    let huidig = xlsx, versie = 1, uploads = 0;
    const postVan = [];
    await ctx.route('https://voorbeeld.sharepoint.com/**', r => {
      const req = r.request(), url = req.url();
      verzoeken.push(url);
      if (url.includes('/Doc.aspx')) return r.fulfill({ status: 200, contentType: 'text/html', body: '<html><body>Excel Online (nep)</body></html>' });
      if (modus === 'inlog') return r.fulfill({ status: 200, contentType: 'text/html', body: '<html>Aanmelden</html>' });
      // Zoals de echte SharePoint (gemeten): POST vanaf chrome-extension:// geweigerd, vanaf SharePoint zelf goed.
      if (req.method() === 'POST') postVan.push((req.headers().origin || '').split(':')[0]);
      if (req.method() === 'POST' && /^chrome-extension:/.test(req.headers().origin || '')) return r.fulfill({ status: 403, body: '' });
      if (url.endsWith('/_api/contextinfo')) return r.fulfill({ status: 200, contentType: 'application/json', body: JSON.stringify({ FormDigestValue: 'digest' }) });
      if (url.includes('/$value') && req.method() === 'POST') {
        const h = req.headers();
        if (modus === 'slot') return r.fulfill({ status: 423, body: '' });
        if (h['x-http-method'] !== 'PUT' || h['x-requestdigest'] !== 'digest') return r.fulfill({ status: 400, body: '' });
        if (h['if-match'] !== `"{x},${versie}"`) return r.fulfill({ status: 412, body: '' });
        huidig = req.postDataBuffer(); versie++; uploads++;
        return r.fulfill({ status: 204, body: '' });
      }
      if (url.includes('/$value')) return r.fulfill({ status: 200, contentType: 'application/octet-stream', body: huidig });
      // een gewoon tabblad (geen Accept: json) krijgt XML, zoals de echte SharePoint
      if (!/json/.test(req.headers().accept || '')) return r.fulfill({ status: 200, contentType: 'application/atom+xml', body: '<?xml version="1.0"?><entry xmlns="http://www.w3.org/2005/Atom"><title>Planning.xlsx</title></entry>' });
      return r.fulfill({ status: 200, contentType: 'application/json;odata=nometadata', body: JSON.stringify({ Name: 'Planning.xlsx', TimeLastModified: '2026-08-20T10:00:00Z', ETag: `"{x},${versie}"` }) });
    });
    const inExcel = async stuk => (await Planning.leesBestand(alsAb(huidig))).items.find(i => i.origineel.includes(stuk));
    // Alles wat niet nagebootst is, mag niet het internet op
    await ctx.route(u => !/^https:\/\/voorbeeld\.sharepoint\.com\//.test(u.href) && /^https?:/.test(u.href), r => { verzoeken.push('GEBLOKKEERD ' + r.request().url()); r.abort(); });
    // Nagebootste GitHub (openbare repo, zelfde werkwijze als Simulise-RV): main staat op 9.9.9 met een nieuw bestand.
    // Later geregistreerd = gaat voor de blokkade hierboven.
    const gitHash = t => require('crypto').createHash('sha1').update(`blob ${Buffer.byteLength(t)}\0${t}`).digest('hex');
    const GH_MAIN = { 'manifest.json': JSON.stringify({ name: 'Jaarplanning RV', version: '9.9.9' }), 'lib/nieuw.js': '// nieuw', 'README.md': 'zelfde' };
    const ghVragen = [];
    await ctx.route('https://raw.githubusercontent.com/**', r => {
      const m = new URL(r.request().url()).pathname.match(/^\/apielotje\/Jaarplanning-RV\/([^/]+)\/(.+)$/);
      ghVragen.push(`raw ${m && m[1]} ${m && m[2]}`);
      const t = m && /^(main|sha-main)$/.test(m[1]) ? GH_MAIN[decodeURIComponent(m[2])] : null;
      return t == null ? r.fulfill({ status: 404, body: '404' }) : r.fulfill({ contentType: 'text/plain', body: t });
    });
    await ctx.route('https://api.github.com/**', r => {
      const pad = new URL(r.request().url()).pathname.replace('/repos/apielotje/Jaarplanning-RV', '');
      ghVragen.push(`api ${pad}`);
      if (pad === '/commits/main') return r.fulfill({ contentType: 'text/plain', body: 'sha-main' });
      if (pad === '/git/trees/sha-main') return r.fulfill({ contentType: 'application/json',
        body: JSON.stringify({ truncated: false, tree: Object.entries(GH_MAIN).map(([p, t]) => ({ path: p, type: 'blob', sha: gitHash(t) })) }) });
      return r.fulfill({ status: 404, body: '{}' });
    });

    let [sw] = ctx.serviceWorkers();
    if (!sw) sw = await ctx.waitForEvent('serviceworker');
    const id = new URL(sw.url()).host;
    const page = await ctx.newPage();
    // Alleen voor de test: een tabblad dat de extensie zelf opent, ziet Playwright pas als het er al is, zodat de
    // nagebootste SharePoint het eerste verzoek mist. Daarom eerst leeg openen en dan pas naar SharePoint sturen.
    await page.addInitScript(() => {
      if (!globalThis.chrome || !chrome.tabs || !chrome.tabs.create) return;
      const orig = chrome.tabs.create.bind(chrome.tabs);
      chrome.tabs.create = async o => {
        if (!/sharepoint/.test(o.url || '')) return orig(o);
        const t = await orig({ url: 'about:blank', active: false });
        await new Promise(r => setTimeout(r, 400));
        await chrome.tabs.update(t.id, { url: o.url });
        return t;
      };
    });
    const consoleFouten = [];
    page.on('pageerror', e => consoleFouten.push(String(e)));
    page.on('console', m => { if (m.type() === 'error' && !/Jaarplanning RV/.test(m.text()) && !/status of (423|403)/.test(m.text())) consoleFouten.push(m.text()); }); // 423 = nagebootst slot, 403 = geweigerde POST vanaf de extensiepagina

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

    // Excel-pagina van dit bestand (excelknop.js): zelf geopend = kalender in hetzelfde tabblad; vanuit de kalender =
    // Excel in hetzelfde tabblad, met knopje terug
    {
      const doc = g => `https://voorbeeld.sharepoint.com/teams/Team/_layouts/15/Doc.aspx?sourcedoc=%7B${g}-2222-3333-4444-555555555555%7D&action=default`;
      const kalUrl = `chrome-extension://${id}/kalender.html`;
      const aantal = () => ctx.pages().length;
      // 1. Excel zelf openen: dit tabblad wordt de kalender, geen extra tabblad
      const tab = await ctx.newPage();
      const voor = aantal();
      await tab.goto(doc('11111111')).catch(() => {});
      await tab.waitForURL(u => String(u).startsWith(kalUrl), { timeout: 5000 }).catch(() => {});
      check('Excel zelf geopend: hetzelfde tabblad wordt de kalender', tab.url().startsWith(kalUrl), tab.url());
      gelijk('geen extra tabblad', aantal(), voor);
      await tab.waitForSelector('.item');
      // 2. Open in Excel vanuit de kalender: zelfde tabblad, Excel blijft (ook na verversen), knopje terug
      const href = await tab.getAttribute('#openExcel', 'href');
      check('knop Excel laat door (jprv=excel) en opent geen nieuw tabblad', href.includes('jprv=excel') && !(await tab.getAttribute('#openExcel', 'target')), href);
      await tab.click('#openExcel');
      await tab.waitForSelector('#jprv-knop', { timeout: 5000 }).catch(() => {});
      check('Open in Excel: zelfde tabblad met knop Naar kalender', tab.url().includes('sharepoint') && await tab.locator('#jprv-knop').count() === 1, tab.url());
      gelijk('nog steeds geen extra tabblad', aantal(), voor);
      await tab.reload();
      await tab.waitForSelector('#jprv-knop', { timeout: 5000 }).catch(() => {});
      check('verversen: Excel blijft', tab.url().includes('sharepoint') && await tab.locator('#jprv-knop').count() === 1);
      if (process.env.SCHERMAFDRUK) await tab.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'excelknop.png') });
      await tab.click('#jprv-knop');
      await tab.waitForURL(u => String(u).startsWith(kalUrl), { timeout: 5000 }).catch(() => {});
      check('knop Naar kalender: zelfde tabblad', tab.url().startsWith(kalUrl), tab.url());
      gelijk('knop: geen extra tabblad', aantal(), voor);
      await tab.goto(doc('99999999'));
      await tab.waitForTimeout(800);
      check('ander Excel-bestand: niets', tab.url().includes('99999999') && await tab.locator('#jprv-knop').count() === 0);
      await tab.close();
      await page.bringToFront();
    }

    gelijk('maandtitel', (await page.textContent('#maand')).trim(), 'augustus 2026');
    const opening = page.locator('.item', { hasText: 'Vliegerdag' });
    gelijk('rood item heeft klasse nieuw', await opening.getAttribute('class'), 'item activiteit label-activiteit nieuw');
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
    const voor = await page.locator('.item.label-vergadering').count();
    await page.click('.labelknop.vergadering');
    check('label Vergaderingen verbergen', voor > 0 && await page.locator('.item.label-vergadering').count() === 0, voor);
    check('activiteiten blijven staan', await page.locator('.item.label-activiteit').count() > 0);
    await page.click('.labelknop.vergadering');
    const alle = await page.locator('.item').count();
    check('Nieuw staat aan zoals de andere labels', (await page.getAttribute('.labelknop.nieuw', 'aria-pressed')) === 'true');
    await page.click('.labelknop.nieuw');
    check('Nieuw uit: rode items weg, rest blijft', await page.locator('.item.nieuw').count() === 0 && await page.locator('.item').count() > 0);
    await page.click('.labelknop.nieuw');
    await page.click('.labelknop.nieuw', { modifiers: ['Control'] });
    check('Ctrl+klik Nieuw: alleen nieuwe items', await page.locator('.item:not(.nieuw)').count() === 0 && await page.locator('.item.nieuw').count() > 0);
    check('Ctrl+klik: knop toont "alleen"', await page.locator('.labelknop.nieuw.alleen').count() === 1);
    await page.click('.labelknop.nieuw', { modifiers: ['Control'] });
    gelijk('nog een Ctrl+klik: alles weer zichtbaar', await page.locator('.item').count(), alle);
    await page.click('.labelknop.activiteit', { modifiers: ['Control'] });
    check('Ctrl+klik Activiteiten: alleen activiteiten', await page.locator('.item:not(.label-activiteit)').count() === 0 && await page.locator('.item').count() > 0);
    await page.click('.labelknop.activiteit', { modifiers: ['Control'] });
    gelijk('en weer alles', await page.locator('.item').count(), alle);

    // Volgende maand met de pijltjestoets; zoeken
    await page.keyboard.press('ArrowRight');
    gelijk('volgende maand', (await page.textContent('#maand')).trim(), 'september 2026');
    check('pizzacursus staat op 1 september', await page.locator('.cel.dag:not(.buiten)', { hasText: 'Pizzacursus' }).count() >= 1);
    await page.fill('#zoek', 'bootjes');
    gelijk('zoeken markeert', await page.locator('.item.zoektreffer').count(), 1);
    gelijk('zoektreffer is geen checklist-chip', await page.locator('.item.treffer').count(), 0);
    gelijk('zoekwoord licht op', (await page.locator('.item.zoektreffer mark.zoekwoord').first().textContent()).toLowerCase(), 'bootjes');
    gelijk('teller in het zoekveld', (await page.textContent('#zoekTeller')).trim(), '1');
    check('zoekveld geel en body.zoekt', await page.evaluate(() => document.body.classList.contains('zoekt') && document.getElementById('zoek').classList.contains('actief')));
    check('andere items vervagen', await page.evaluate(() => {
      const ander = document.querySelector('#raster .item:not(.zoektreffer)'), raak = document.querySelector('#raster .item.zoektreffer');
      return ander && Number(getComputedStyle(ander).opacity) < .5 && Number(getComputedStyle(raak).opacity) === 1;
    }));
    if (process.env.SCHERMAFDRUK) await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'zoeken.png') });
    await page.fill('#zoek', 'bestaatniet');
    check('geen treffers: rode teller 0', await page.evaluate(() => { const t = document.getElementById('zoekTeller'); return !t.hidden && t.textContent === '0' && t.classList.contains('geen'); }));
    await page.fill('#zoek', '');
    check('leeg zoekveld: alles weer normaal', await page.evaluate(() => !document.body.classList.contains('zoekt') && document.getElementById('zoekTeller').hidden));

    // ---------- bewerken ----------
    await page.click('#vorige');
    page.on('dialog', d => d.accept());
    // Nieuw item via de plus op 26 augustus
    await page.hover('.cel.dag[data-datum="2026-08-26"]');
    await page.click('.cel.dag[data-datum="2026-08-26"] .plus');
    await page.waitForSelector('#bewerkDialoog[open]');
    gelijk('formulier: datum ingevuld', await page.inputValue('#fDatum'), '2026-08-26');
    check('formulier: rood staat standaard aan', await page.isChecked('#fRood'));
    await page.fill('#fTitel', 'Taart eten');
    await page.fill('#fTijd', '10.00');
    gelijk('voorbeeld van de regel', (await page.textContent('#fVoorbeeld')).trim(), 'wo 26-8 10:00 Taart eten');
    check('voorbeeld zegt welke cel', (await page.textContent('#fWaar')).includes('cel B7'));
    await page.click('#bewerkForm button[type=submit]');
    await page.waitForSelector('#toast:not([hidden])');
    check('eerst direct geprobeerd, daarna via een SharePoint-tabblad', postVan[0] === 'chrome-extension' && postVan.includes('https'), postVan);
    check('het SharePoint-tabblad is weer dicht', !ctx.pages().some(p => p.url().includes('voorbeeld.sharepoint.com')), ctx.pages().map(p => p.url()));
    check('melding opgeslagen', (await page.textContent('#toast')).includes('Opgeslagen in Excel'), await page.textContent('#toast'));
    const taart = await inExcel('Taart eten');
    gelijk('in Excel: rood op 26-8 om 10:00', taart && [taart.bron.cel, taart.datums, taart.tijd, taart.nieuw], ['B7', ['2026-08-26'], '10:00', true]);
    check('in de kalender, niet meer wachtend', await page.locator('.cel.dag[data-datum="2026-08-26"] .item:not(.wacht)', { hasText: 'Taart eten' }).count() === 1);
    // Het geschreven bestand moet strikte XML zijn (zoals Excel het leest)
    const xmlFouten = await page.evaluate(async b64 => {
      const bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
      const zip = await Xlsx.unzip(bytes.buffer);
      const uit = [];
      for (const n of zip.namen) if (/\.(xml|rels)$/.test(n)) {
        const doc = new DOMParser().parseFromString(await zip.tekst(n), 'application/xml');
        if (doc.querySelector('parsererror')) uit.push(n);
      }
      return uit;
    }, Buffer.from(huidig).toString('base64'));
    gelijk('geschreven XML is geldig', xmlFouten, []);

    // Ongedaan maken via de melding
    await page.click('#toast button');
    await page.waitForFunction(() => document.querySelector('#toast').textContent.includes('Ongedaan gemaakt'));
    check('ongedaan gemaakt in Excel', !(await inExcel('Taart eten')));
    gelijk('bestand weer als eerst', await verschil(alsAb(xlsx), alsAb(huidig)), []);

    // Excel open bij iemand: wachtrij, item zichtbaar als wachtend, later vanzelf opgeslagen
    modus = 'slot';
    await page.click('#nieuwKnop');
    await page.fill('#fDatum', '2026-08-27');
    await page.fill('#fTitel', 'Picknick');
    await page.click('#bewerkForm button[type=submit]');
    await page.waitForFunction(() => /open in Excel/.test(document.querySelector('#wachtrij').textContent));
    check('wachtend item in de kalender', await page.locator('.cel.dag[data-datum="2026-08-27"] .item.wacht', { hasText: 'Picknick' }).count() === 1);
    check('wachtrij bewaard', (await page.evaluate(() => chrome.storage.local.get('wachtrij').then(x => x.wachtrij.length))) === 1);
    modus = 'goed';
    check('wachtrij: knopje in de hoek, oranje, teller 1', await page.isVisible('#wachtrijKnop.slot') && (await page.textContent('#wachtrijTeller')) === '1');
    check('wachtrij: lijstje dicht, kalender springt niet', await page.isHidden('#wachtrijLijst'));
    await page.click('#wachtrijKnop');
    check('wachtrij: lijstje klapt uit', await page.isVisible('#wachtrijLijst') && (await page.textContent('#wachtrijLijst')).includes('Picknick'));
    if (process.env.SCHERMAFDRUK) await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'wachtrij-open.png') });
    await page.click('#wachtrijLijst button:has-text("Nu proberen")');
    await page.waitForSelector('#wachtrij', { state: 'hidden' });
    check('na het slot opgeslagen', !!(await inExcel('Picknick')));

    // Slepen naar een andere dag = verplaatsen (en rood)
    await page.dragAndDrop('.item:has-text("Plantjes water geven")', '.cel.dag[data-datum="2026-08-28"]');
    await page.waitForFunction(() => /verplaatst/.test(document.querySelector('#toast').textContent));
    const plant = await inExcel('Plantjes');
    gelijk('versleept naar 28-8, rood, tijd behouden', plant && [plant.datums, plant.tijd, plant.nieuw], [['2026-08-28'], '09:00', true]);

    // Bewerken via de details; maak zwart; verwijderen
    await page.click('.item:has-text("Vliegerdag")');
    await page.click('#details button:has-text("Maak zwart")');
    await page.waitForFunction(() => /zwart gemaakt/.test(document.querySelector('#toast').textContent));
    gelijk('zwart gemaakt in Excel', (await inExcel('Vliegerdag')).nieuw, false);
    await page.click('.item:has-text("Vliegerdag")');
    await page.click('#details button:has-text("Bewerken")');
    await page.waitForSelector('#bewerkDialoog[open]');
    gelijk('bewerken: titel ingevuld', await page.inputValue('#fTitel'), 'Vliegerdag');
    check('bewerken: gewijzigd = rood', await page.isChecked('#fRood'));
    await page.fill('#fTitel', 'Vliegerfeest');
    await page.click('#bewerkForm button[type=submit]');
    await page.waitForFunction(() => /gewijzigd/.test(document.querySelector('#toast').textContent));
    const vf = await inExcel('Vliegerfeest');
    gelijk('gewijzigd in Excel', vf && [vf.datums, vf.nieuw, !(await inExcel('Vliegerdag'))], [['2026-08-27'], true, true]);
    await page.click('.item:has-text("Vliegerfeest")');
    await page.click('#details button:has-text("Bewerken")');
    await page.click('#fVerwijder');
    await page.waitForFunction(() => /weggehaald/.test(document.querySelector('#toast').textContent));
    check('verwijderd uit Excel', !(await inExcel('Vliegerfeest')));
    gelijk('alleen B7 aangepast over alle bewerkingen', await verschil(alsAb(xlsx), alsAb(huidig)), ['PLANNING & ZO!B7']);

    // ---------- weergaven ----------
    const tel = sel => page.locator(sel).count();
    await page.click('#weergaven button[data-w="week"]');
    check('week: één weekrij met 7 dagen', await tel('.cel.week') === 1 && await tel('.cel.dag') === 7);
    check('week: titel met weeknummer', /^Week 35 · 24 aug/.test((await page.textContent('#maand')).trim()), await page.textContent('#maand'));
    check('week: adres onthoudt weergave', page.url().includes('weergave=week'));
    await page.click('#volgende');
    check('week: volgende = week 36', (await page.textContent('#maand')).startsWith('Week 36'));
    const verwachtPer = await page.evaluate(() => chrome.storage.local.get('cache').then(c => {
      const ws = c.cache.data.weken; const per = ws.find(w => w.maandag === '2026-08-31').periode;
      return ws.filter(w => w.periode === per).length;
    }));
    await page.keyboard.press('p');
    check('periode (toets P): alle weken van de periode', await tel('.cel.week') === verwachtPer && verwachtPer > 1, [await tel('.cel.week'), verwachtPer]);
    check('periode: titel', /^P1 · week 35/.test((await page.textContent('#maand')).trim()), await page.textContent('#maand'));
    await page.click('#volgende');
    check('periode: volgende = periode 2', /^P2 · /.test((await page.textContent('#maand')).trim()), await page.textContent('#maand'));
    await page.click('#weergaven button[data-w="jaar"]');
    const alleWeken = await page.evaluate(() => chrome.storage.local.get('cache').then(c => c.cache.data.weken.length));
    check('schooljaar: alle weken', await tel('.cel.week') === alleWeken, [await tel('.cel.week'), alleWeken]);
    check('schooljaar: kopje per periode', await page.locator('.tussenkop:not(.gat)').count() >= 2);
    check('schooljaar: vorige/volgende uit', await page.isDisabled('#vorige') && await page.isDisabled('#volgende'));
    check('schooljaar: titel', /^Schooljaar 2026-2027/.test((await page.textContent('#maand')).trim()), await page.textContent('#maand'));
    check('schooljaar: bewerken werkt ook hier (+ op een dag)', await tel('.cel.dag[data-datum="2026-08-26"] .plus') === 1);
    await page.reload();
    await page.waitForSelector('.cel.week');
    check('weergave blijft na herladen', (await page.getAttribute('#weergaven button[data-w="jaar"]', 'aria-pressed')) === 'true');
    await page.click('#weergaven button[data-w="maand"]');
    await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
    await page.waitForSelector('.item');
    gelijk('oud adres ?maand= werkt nog', (await page.textContent('#maand')).trim(), 'augustus 2026');

    // ---------- labels, weekend, vandaag, kantelen ----------
    await page.click('#nieuwKnop');
    await page.fill('#fDatum', '2026-08-25');
    await page.selectOption('#fSoort', 'overleg');
    await page.fill('#fTitel', 'Studentbespreking groep A');
    check('formulier: overleg komt in de overlegrij', (await page.textContent('#fWaar')).includes('cel B8'), await page.textContent('#fWaar'));
    await page.click('#bewerkForm button[type=submit]');
    await page.waitForFunction(() => /toegevoegd/.test(document.querySelector('#toast').textContent));
    check('studentbespreking krijgt eigen label', await page.locator('.item.label-student', { hasText: 'Studentbespreking groep A' }).count() === 1);
    await page.click('.labelknop.student');
    check('label Studentbesprekingen verbergen', await page.locator('.item.label-student').count() === 0);
    await page.click('.labelknop.student');
    gelijk('labels bewaard', await page.evaluate(() => chrome.storage.local.get('weergave').then(x => x.weergave.labels).then(l => [l.activiteit, l.vergadering, l.student])), [true, true, true]);

    await page.click('#instellingenKnop');
    await page.click('#toonWeekend');
    await page.keyboard.press('Escape');
    check('weekend uit: 5 dagkolommen', await page.locator('.dagkop').count() === 6 && await page.locator('.cel.dag.weekend').count() === 0, await page.locator('.dagkop').count());
    await page.click('#instellingenKnop');
    await page.click('#toonWeekend');
    await page.keyboard.press('Escape');
    check('weekend weer aan', await page.locator('.cel.dag.weekend').count() > 0);

    await page.click('#weergaven button[data-w="periode"]');
    check('kantelknop alleen bij periode', await page.isVisible('#kantel'));
    await page.click('#kantel');
    const weekKol = await page.locator('.raster.gekanteld .cel.week').count();
    check('gekanteld: weken als kolommen, dagen als rijen', weekKol > 1 && await page.locator('.raster.gekanteld .rijkop').count() === 7, [weekKol, await page.locator('.rijkop').count()]);
    check('gekanteld: item staat op de juiste dag', await page.locator('.cel.dag[data-datum="2026-08-25"] .item', { hasText: 'Studentbespreking groep A' }).count() === 1);
    gelijk('gekanteld bewaard', await page.evaluate(() => chrome.storage.local.get('weergave').then(x => x.weergave.gekanteld)), true);
    await page.click('#kantel');
    check('kantelen terug', await page.locator('.raster.gekanteld').count() === 0);
    await page.click('#weergaven button[data-w="maand"]');
    await page.click('#weergaven button[data-w="week"]');
    check('kantelknop weg buiten periode', await page.isHidden('#kantel'));
    await page.click('#vandaag');
    check('Vandaag gaat naar de week van vandaag', await page.evaluate(() => {
      const d = new Date(); const s = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      return !!document.querySelector(`.cel.dag[data-datum="${s}"]`);
    }));
    await page.click('#weergaven button[data-w="maand"]');
    await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
    await page.waitForSelector('.item');

    // ---------- weekkop aanpassen ----------
    await page.locator('.cel.week', { hasText: 'Week 36' }).locator('.thema').click();
    await page.waitForSelector('#kopDialoog[open]');
    gelijk('kopvenster: thema ingevuld', await page.inputValue('#kThema'), 'Zomer & Ballonfeest');
    await page.fill('#kThema', 'Zomer & Ballonfeest\nOpen dag');
    await page.click('#kopForm button[type=submit]');
    await page.waitForFunction(() => /kop aangepast/.test(document.querySelector('#toast').textContent));
    const pk2 = await Planning.leesBestand(alsAb(huidig));
    const w36 = pk2.weken.find(w => w.nr === 36);
    gelijk('kop in Excel: Open dag rood erbij', [w36.thema, w36.themaStukken.filter(x => x.nieuw).map(x => x.t.trim())], ['Zomer & Ballonfeest\nOpen dag', ['Ballonfeest\nOpen dag']]);
    check('kop in de kalender', (await page.locator('.cel.week', { hasText: 'Week 36' }).locator('.thema').textContent()).includes('Open dag'));
    await page.click('#toast button');
    await page.waitForFunction(() => /Ongedaan gemaakt/.test(document.querySelector('#toast').textContent));
    gelijk('kop ongedaan gemaakt', (await Planning.leesBestand(alsAb(huidig))).weken.find(w => w.nr === 36).thema, 'Zomer & Ballonfeest');

    // ---------- controle ----------
    check('controleknop met teller', (await page.textContent('#controleTeller')) === '6', await page.textContent('#controleTeller'));
    await page.click('#controleKnop');
    await page.waitForSelector('#controleDialoog[open]');
    gelijk('controle: groepen', await page.locator('.controlegroep h3').allTextContents(), ['Foute data (2)', 'Notatie (4)']);
    gelijk('controle: knop telt alleen aangevinkt', await page.textContent('#cDoe'), '4 regels kloppend maken');
    await page.click('.controlegroep.fout input[type=radio] >> nth=1');
    gelijk('controle: keuze telt mee', await page.textContent('#cDoe'), '5 regels kloppend maken');
    if (process.env.SCHERMAFDRUK) await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'controle.png') });
    await page.click('#cDoe');
    await page.waitForFunction(() => /5 regels kloppend gemaakt/.test(document.querySelector('#toast').textContent));
    const pc2 = await Planning.leesBestand(alsAb(huidig));
    check('controle in Excel', pc2.items.some(i => i.origineel.startsWith('wo 2-9 schaakles')) && pc2.items.some(i => i.origineel === 'zo 13-9 Te laat'));
    await page.waitForFunction(() => document.querySelector('#controleTeller').textContent === '1'); // de andere foute datum bleef op "laten"
    await page.click('#toast button');
    await page.waitForFunction(() => /Ongedaan gemaakt/.test(document.querySelector('#toast').textContent));
    check('controle ongedaan gemaakt', (await Planning.leesBestand(alsAb(huidig))).items.some(i => i.origineel.startsWith('Wo-2-9')));

    // ---------- kop blijft één regel ----------
    for (const w of ['maand', 'lijst', 'periode', 'checklist']) {
      await page.click(`#weergaven button[data-w="${w}"]`);
      for (const b of [1920, 1500, 1366, 1280, 1150, 1024, 960, 860]) {
        await page.setViewportSize({ width: b, height: 800 });
        const h = await page.evaluate(() => document.querySelector('.kop').offsetHeight);
        check(`kop in één regel bij ${b}px (${w})`, h < 50, h);
      }
    }
    await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
    await page.waitForSelector('.item');
    await page.setViewportSize({ width: 1500, height: 950 });

    // ---------- lijst en selectie ----------
    await page.keyboard.press('l');
    await page.waitForSelector('#lijst:not([hidden]) .lijstrij');
    check('lijst: raster weg, één regel per item (geen weekkoppen)', await page.isHidden('#raster') && await tel('#lijst tbody[data-ma]') >= 3 && await tel('#lijst .weekkop') === 0);
    check('lijst: periodekopjes en vakantieweken', await tel('#lijst .periodekop') === 2 && (await page.locator('#lijst .bijzonder').allTextContents()).some(t => t.includes('Kerstvakantie')));
    check('lijst: één vinkje per rij', await tel('#lijst tbody input') === await tel('#lijst .lijstrij:not(.wacht)'));
    for (const k of ['activiteit', 'vergadering', 'student']) await page.click('.labelknop.' + k);
    const alleenRood = await page.locator('.lijstrij').evaluateAll(r => r.map(x => x.classList.contains('nieuw')));
    check('alleen label Nieuw aan: alle rode items', alleenRood.length > 1 && alleenRood.every(Boolean), alleenRood);
    for (const k of ['activiteit', 'vergadering', 'student']) await page.click('.labelknop.' + k);
    check('lijst: regel met datum en tijd', (await page.locator('.lijstrij', { hasText: 'Fietsenstalling' }).textContent()).includes('ma 24-813:00'));
    await page.locator('.lijstrij', { hasText: 'Picknick' }).click();
    await page.locator('.lijstrij', { hasText: 'Bootjesdag' }).click();
    if (process.env.SCHERMAFDRUK) await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'lijst.png') });
    check('selectiebalk', await page.isVisible('#selectie') && (await page.textContent('#sTeller')).startsWith('2 items'));
    await ctx.grantPermissions(['clipboard-read', 'clipboard-write']);
    await page.click('#sKopieer');
    gelijk('kopiëren: elk item een regel', await page.evaluate(() => navigator.clipboard.readText()), 'do 27-8 Picknick\nvr 11-9 Bootjesdag');
    await page.click('#sZwart');
    await page.waitForFunction(() => /2 items zwart gemaakt/.test(document.querySelector('#toast').textContent));
    gelijk('bulk zwart in Excel', [(await inExcel('Picknick')).nieuw, (await inExcel('Bootjesdag')).nieuw], [false, false]);
    check('selectie leeg na actie', await page.isHidden('#selectie'));
    await page.fill('#zoek', 'koffie');
    check('lijst: zoeken filtert', await tel('.lijstrij') >= 1 && (await page.locator('.lijstrij').allTextContents()).every(t => /koffie/i.test(t)));
    await page.fill('#zoek', '');
    await page.click('#toast button');
    await page.waitForFunction(() => /Ongedaan gemaakt/.test(document.querySelector('#toast').textContent));
    gelijk('bulk ongedaan', (await inExcel('Bootjesdag')).nieuw, true);
    await page.click('#weergaven button[data-w="maand"]');
    await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
    await page.waitForSelector('.item');
    await page.click('.item:has-text("Fietsenstalling")', { modifiers: ['Control'] });
    check('Ctrl+klik selecteert in de kalender', await page.isVisible('#selectie') && await tel('.item.gekozen') === 1 && await page.isHidden('#details'));
    await page.click('#sWeg');
    await page.waitForFunction(() => /weggehaald/.test(document.querySelector('#toast').textContent));
    check('bulk verwijderen in Excel', !(await inExcel('Fietsenstalling')));
    await page.click('#toast button');
    await page.waitForFunction(() => /Ongedaan gemaakt/.test(document.querySelector('#toast').textContent));

    // ---------- checklist ----------
    await page.keyboard.press('c');
    await page.waitForSelector('#checklist:not([hidden]) .checkrij');
    gelijk('checklist: punten', await tel('.checkrij'), 6);
    check('checklist: vinkje uit Excel aangevinkt', await page.locator('.checkrij', { hasText: 'Vliegers' }).locator('input').isChecked()
      && !(await page.locator('.checkrij', { hasText: 'Bootjes' }).locator('input').isChecked()));
    await page.locator('.checkrij', { hasText: 'Pizzacursus' }).locator('.klopt').first().click();
    await page.waitForSelector('.checkrij.klaar:has-text("Pizzacursus") .treffer.bevestigd');
    check('checklist: klopt = afgevinkt met dat item', (await page.locator('.checkrij', { hasText: 'Pizzacursus' }).locator('.treffer').count()) === 1
      && await page.locator('.checkrij', { hasText: 'Pizzacursus' }).locator('input').isChecked());
    await page.locator('.checkrij', { hasText: 'Pizzacursus' }).locator('input').uncheck();
    await page.waitForSelector('.checkrij:not(.klaar):has-text("Pizzacursus") .klopt');
    const koffie = () => page.locator('.checkrij', { hasText: 'Koffieoverleg' }).locator('.trefferpaar .treffer').allTextContents();
    const kVoor = await koffie();
    await page.locator('.checkrij', { hasText: 'Koffieoverleg' }).locator('.kloptniet').first().click();
    await page.waitForSelector('.checkrij:has-text("Koffieoverleg") .neeterug');
    const kNa = await koffie();
    check('checklist: klopt niet = voorstel weg', !kNa.includes(kVoor[0]) && kNa.length >= kVoor.length - 1, [kVoor, kNa]);
    await page.locator('.checkrij', { hasText: 'Koffieoverleg' }).locator('.neeterug').click();
    await page.waitForFunction(() => !document.querySelector('.neeterug'));
    gelijk('checklist: afgewezen terugzetten', await koffie(), kVoor);
    check('checklist: advies gevonden', (await page.locator('.checkrij', { hasText: 'Pizzacursus' }).locator('.treffer').count()) >= 1);
    check('checklist: niet gevonden + In planning', (await page.locator('.checkrij', { hasText: 'Kerstpakketten' }).textContent()).includes('niet gevonden'));
    await page.locator('.checkrij', { hasText: 'Kerstpakketten' }).locator('input').check();
    gelijk('checklist: afvinken bewaard', Object.keys(await page.evaluate(() => chrome.storage.local.get('checklistKlaar').then(x => x.checklistKlaar))), ['kerstpakketten bestellen']);
    await page.locator('.checkrij', { hasText: 'Kerstpakketten' }).locator('button:has-text("In planning")').click();
    gelijk('checklist: formulier met titel', await page.inputValue('#fTitel'), 'Kerstpakketten bestellen');
    await page.click('#fAnnuleer');
    if (process.env.SCHERMAFDRUK) await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'checklist.png') });
    await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
    await page.waitForSelector('.item');

    // ---------- bijwerken vanaf GitHub ----------
    await page.evaluate(() => chrome.storage.local.remove('update'));
    await page.click('#instellingenKnop');
    await page.waitForSelector('#instellingen[open]');
    ghVragen.length = 0;
    await page.click('#bw-doe');
    await page.waitForFunction(() => /9\.9\.9 staat klaar/.test(document.getElementById('bw-status').textContent), null, { timeout: 5000 }).catch(() => {});
    check('bijwerken: nieuwe versie gevonden', /9\.9\.9 staat klaar/.test(await page.textContent('#bw-status')), await page.textContent('#bw-status'));
    check('bijwerken: controleren zonder API (alleen raw)', ghVragen.length === 1 && ghVragen[0] === 'raw main manifest.json', ghVragen);
    gelijk('bijwerken: badge op het icoon', await page.evaluate(() => chrome.action.getBadgeText({})), '↑');
    check('bijwerken: stip op de instellingenknop', await page.evaluate(() => document.getElementById('instellingenKnop').classList.contains('update')));
    gelijk('bijwerken: knop wordt Bijwerken naar', (await page.textContent('#bw-doe')).trim(), 'Bijwerken naar 9.9.9');
    await page.click('#bw-doe');
    await page.waitForFunction(() => /Kies eerst de extensiemap/.test(document.getElementById('bw-melding').textContent), null, { timeout: 3000 }).catch(() => {});
    check('bijwerken: zonder map vraagt hij om de map', /Kies eerst de extensiemap/.test(await page.textContent('#bw-melding')));
    // Extensiemap in OPFS (zelfde soort handle als het kiesvenster geeft)
    await page.evaluate(async () => {
      const wortel = await navigator.storage.getDirectory();
      const d = await wortel.getDirectoryHandle('ext', { create: true });
      for (const [p, t] of Object.entries({ 'manifest.json': JSON.stringify({ name: 'Jaarplanning RV', version: '0.3.0' }), 'README.md': 'zelfde' })) {
        const w = await (await d.getFileHandle(p, { create: true })).createWritable(); await w.write(t); await w.close();
      }
      Bijwerken.herlaad = () => { document.documentElement.dataset.herladen = 'ja'; };
      await Bijwerken.zetMap(d);
    });
    ghVragen.length = 0;
    await page.click('#bw-doe');
    await page.waitForFunction(() => document.documentElement.dataset.herladen === 'ja', null, { timeout: 8000 }).catch(() => {});
    check('bijwerken: eindigt met herladen', await page.evaluate(() => document.documentElement.dataset.herladen === 'ja'));
    const lees = p => page.evaluate(async p => {
      let d = await (await navigator.storage.getDirectory()).getDirectoryHandle('ext');
      const delen = p.split('/'); const f = delen.pop();
      for (const x of delen) d = await d.getDirectoryHandle(x);
      return (await (await d.getFileHandle(f)).getFile()).text();
    }, p).catch(() => null);
    gelijk('bijwerken: manifest naar 9.9.9', JSON.parse(await lees('manifest.json')).version, '9.9.9');
    gelijk('bijwerken: nieuw bestand in submap', await lees('lib/nieuw.js'), '// nieuw');
    check('bijwerken: ongewijzigd bestand niet gedownload', !ghVragen.some(v => v.endsWith(' README.md')), ghVragen);
    check('bijwerken: kalender gaat na herladen weer open', (await page.evaluate(() => chrome.storage.local.get('heropenKalender'))).heropenKalender === '?maand=2026-08');
    await page.evaluate(() => chrome.storage.local.remove(['heropenKalender', 'update']));
    await page.keyboard.press('Escape');

    if (process.env.SCHERMAFDRUK) {
      await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
      await page.waitForSelector('.item');
      await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'kalender-test.png') });
      for (const b of [1500, 1280, 1024, 860]) {
        await page.setViewportSize({ width: b, height: 700 });
        await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, `kop-${b}.png`), clip: { x: 0, y: 0, width: b, height: 120 } });
      }
      await page.setViewportSize({ width: 1500, height: 940 });
      for (const w of ['week', 'periode', 'jaar']) {
        await page.click(`#weergaven button[data-w="${w}"]`);
        await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, `weergave-${w}.png`) });
      }
      await page.click('#weergaven button[data-w="periode"]');
      await page.click('#kantel');
      await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'weergave-gekanteld.png') });
      await page.click('#kantel');
      await page.click('#weergaven button[data-w="maand"]');
      await page.goto(`chrome-extension://${id}/kalender.html?maand=2026-08`);
      await page.waitForSelector('.item');
      await page.click('.item:has-text("Fietsenstalling")');
      await page.click('#details button:has-text("Bewerken")');
      await page.waitForSelector('#bewerkDialoog[open]');
      await page.screenshot({ path: path.join(process.env.SCHERMAFDRUK, 'formulier-test.png') });
      await page.click('#fAnnuleer');
    }

    // Niet ingelogd: melding, oude versie blijft staan
    modus = 'inlog';
    await page.click('#vernieuw');
    await page.waitForSelector('#melding:not([hidden])');
    check('melding bij geen inlog', (await page.textContent('#melding')).includes('[INLOG]'), await page.textContent('#melding'));
    check('oude versie blijft zichtbaar', await page.locator('.item').count() > 0);

    check('verborgen melding is echt weg', await page.evaluate(() => getComputedStyle(document.querySelector('#toast')).display === 'none' || !document.querySelector('#toast').hidden));
    gelijk('geen fouten in de console', consoleFouten, []);
  } finally {
    await ctx.close();
  }
}

(async () => {
  try {
    const xlsx = await deel1();
    await deel1b(xlsx);
    if (!process.argv.includes('--snel')) await deel2(xlsx);
  } catch (e) {
    fouten++;
    console.log('  FOUT: ' + (e && e.stack || e));
  }
  console.log(`\n${goed} goed, ${fouten} fout`);
  process.exit(fouten ? 1 : 0);
})();
