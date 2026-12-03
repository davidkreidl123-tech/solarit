// Rauchtest für die gebaute App (CI). __TESTS__ wird vom Workflow durch den tests-Ordner ersetzt.
// Ausgabe: Zeilen "SMOKE <name> <ergebnis>"; der Workflow prüft auf "SMOKE RESULT pass".
(async () => {
  const A = window.__solaritApi, S = window.__solarit;
  const w = (ms) => new Promise((r) => setTimeout(r, ms));
  const res = {};
  try {
    const info = await window.solarit.appInfo();
    console.log('SMOKE info ' + JSON.stringify(info));
    await A.openPath('__TESTS__/sample.docx');
    await w(800);
    const d = S.active, b = d.body;
    res.render = b.querySelectorAll('.p').length > 15 && b.querySelectorAll('table.tbl').length === 1
      && b.querySelectorAll('img.img').length === 1 && b.querySelectorAll('.p.heading').length >= 3;
    // bearbeiten (über das Modell, damit es ohne Tastatur-Fokus im CI läuft)
    const p = [...b.querySelectorAll('.p')].find((x) => x.textContent.includes('Ende'));
    d.editor.setCaret(p, d.editor.paraLen(p));
    d.editor.insertTextAtSelection('\nSolarit Rauchtest OK');
    await w(2600); // Autosave
    res.saved = !d.dirty && !d.error;
    const before = d.editor.plainText();
    await A.closeDoc(d);
    await A.openPath('__TESTS__/sample.docx');
    const after = S.active.editor.plainText();
    res.reopen = after === before && after.includes('Solarit Rauchtest OK');
    await w(600);
  } catch (e) {
    console.log('SMOKE error ' + e.message);
  }
  console.log('SMOKE checks ' + JSON.stringify(res));
  const pass = ['render', 'saved', 'reopen'].every((k) => res[k] === true);
  console.log('SMOKE RESULT ' + (pass ? 'pass' : 'fail'));
})();
