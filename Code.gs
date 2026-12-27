// Backend da página de disponibilidade (Google Apps Script).
// Guarda uma linha por pessoa na folha "Respostas": Nome | Dados | Atualizado.
// Dados tem o formato "4:MT;5:N" (dia do mês : períodos M=manhã, T=tarde, N=noite).

const NAMES = ['Tiago S.', 'Neves', 'Nuno', 'Tiago R.', 'Ivo', 'Virax'];
const SHEET = 'Respostas';

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['Nome', 'Dados', 'Atualizado']);
    sh.setFrozenRows(1);
  }
  sh.getRange('B:B').setNumberFormat('@'); // texto simples, para não ser convertido
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'save') {
      const name = String(p.name || '');
      const data = String(p.data || '');
      if (NAMES.indexOf(name) < 0) return out_({ ok: false, error: 'nome desconhecido' });
      if (data.length > 600 || !/^(\d{1,2}:[MTN]+;?)*$/.test(data)) return out_({ ok: false, error: 'dados inválidos' });

      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        const sh = sheet_();
        const rows = sh.getDataRange().getValues();
        let row = -1;
        for (let i = 1; i < rows.length; i++) {
          if (rows[i][0] === name) { row = i + 1; break; }
        }
        if (row < 0) row = sh.getLastRow() + 1;
        sh.getRange(row, 1, 1, 3).setValues([[name, data, new Date()]]);
      } finally {
        lock.releaseLock();
      }
      return out_({ ok: true });
    }

    if (p.action === 'list') {
      const sh = sheet_();
      const rows = sh.getDataRange().getValues();
      const answers = {};
      for (let i = 1; i < rows.length; i++) {
        const n = String(rows[i][0]);
        if (NAMES.indexOf(n) >= 0) answers[n] = String(rows[i][1] || '');
      }
      return out_({ ok: true, answers: answers });
    }

    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}
