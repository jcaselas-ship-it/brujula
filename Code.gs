// ===== Tablero personal · servidor en Google Sheets =====
// 1) Cambia la clave por una tuya (la misma que escribirás en el tablero).
const CLAVE = 'CAMBIA_ESTA_CLAVE';

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (_) { return out({ error: 'Petición no válida' }); }
  if (req.key !== CLAVE) return out({ error: 'Clave incorrecta' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = hoja('_datos');
    const cur = leer(sh);
    if (req.action === 'get') return out({ data: cur });
    if (req.action === 'save') {
      if (cur && cur.rev > req.base) return out({ conflict: true, data: cur });
      escribir(sh, req.data);
      vista(req.data);
      return out({ ok: true });
    }
    return out({ error: 'Acción desconocida' });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ ok: true, info: 'Tablero activo' }); }

function hoja(n) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(n) || ss.insertSheet(n);
}

// Los datos se guardan como JSON troceado en la columna A de "_datos".
// Cada trozo lleva una "x" delante para que Sheets no lo convierta en número o fórmula.
function leer(sh) {
  const n = sh.getLastRow();
  if (!n) return null;
  const s = sh.getRange(1, 1, n, 1).getValues().map(r => String(r[0]).slice(1)).join('');
  return s ? JSON.parse(s) : null;
}

function escribir(sh, d) {
  const s = JSON.stringify(d), parts = [];
  for (let i = 0; i < s.length; i += 40000) parts.push(['x' + s.slice(i, i + 40000)]);
  sh.clearContents();
  sh.getRange(1, 1, parts.length, 1).setValues(parts);
}

// Hoja "Tablero": copia legible para consultar o imprimir. Se regenera en cada guardado.
function vista(d) {
  const sh = hoja('Tablero');
  const E = { v: '🟢', m: '🟡', x: '🔴', p: '⚪' };
  const rows = [['Área', 'Caja', 'Estado', 'Próxima acción', 'Fecha', 'Otras tareas', 'Notas', 'Actualizado']];
  d.areas.forEach(a => {
    (a.boxes || []).forEach(b => {
      const t = b.tasks || [];
      rows.push([a.name, b.name, E[b.status] || '', t[0] ? t[0].t : '', t[0] ? (t[0].d || '') : '',
        t.slice(1).map(x => x.t + (x.d ? ' (' + x.d + ')' : '')).join(' | '),
        b.notes || '', b.updated ? new Date(b.updated).toISOString().slice(0, 10) : '']);
    });
    (a.items || []).forEach(i => rows.push([a.name, i.text, E[i.status] || '', '', '', '', '', '']));
  });
  sh.clearContents();
  const r = sh.getRange(1, 1, rows.length, 8);
  r.setNumberFormat('@');
  r.setValues(rows);
  sh.setFrozenRows(1);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
