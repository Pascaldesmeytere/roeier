// Online opslag voor Mijn Roeier.
// Vervang de code hieronder door een eigen geheime code (minstens 8 tekens).
const CODE = 'VERVANG-MIJ';
const KOLOMMEN = ['id', 'naam', 'datum', 'seconden', 'meter', 'slagen', 'kcal'];

function doPost(e) {
  const vraag = JSON.parse(e.postData.contents);
  if (CODE === 'VERVANG-MIJ') return antwoord({ ok: false, error: 'Stel eerst je eigen code in het script in' });
  if (vraag.code !== CODE) return antwoord({ ok: false, error: 'Verkeerde code' });

  const slot = LockService.getScriptLock();
  slot.waitLock(20000);
  try {
    const blad = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    const rijen = new Map();
    if (blad.getLastRow() > 1) {
      blad.getRange(2, 1, blad.getLastRow() - 1, KOLOMMEN.length).getValues()
        .forEach(r => rijen.set(String(r[0]), r));
    }
    (vraag.wissen || []).forEach(id => rijen.delete(String(id)));
    (vraag.rijen || []).forEach(r => rijen.set(String(r.id), [
      String(r.id), String(r.naam).replace(/^[=+\-@]+/, '').slice(0, 20),
      new Date(Number(r.id)).toISOString(),
      Number(r.seconden) || 0, Number(r.meter) || 0, Number(r.slagen) || 0, Number(r.kcal) || 0
    ]));

    const alles = [...rijen.values()].sort((a, b) => Number(b[0]) - Number(a[0]));
    blad.clearContents();
    const uit = [KOLOMMEN, ...alles];
    const bereik = blad.getRange(1, 1, uit.length, KOLOMMEN.length);
    bereik.setNumberFormat('@');
    bereik.setValues(uit);

    return antwoord({ ok: true, rijen: alles.map(r => ({
      id: String(r[0]), naam: String(r[1]), seconden: Number(r[3]),
      meter: Number(r[4]), slagen: Number(r[5]), kcal: Number(r[6])
    })) });
  } finally {
    slot.releaseLock();
  }
}

function antwoord(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
