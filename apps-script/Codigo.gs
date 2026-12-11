/**
 * Registro de pedidos – Planicie del Golf (MC DESARROLLADORA INMOBILIARIA)
 * Hoja de Google que guarda cada pedido de la app y entrega la numeración correlativa.
 * Instalación: Extensiones > Apps Script, pegar este código, Implementar > Nueva implementación >
 * Aplicación web, Ejecutar como: Yo, Quién tiene acceso: Cualquier persona. Copiar la URL /exec.
 */
const HOJA = 'PEDIDOS';
const CLAVE_ANULAR = '2026'; // cámbiala: clave que se pide en la app para eliminar un pedido
const ULTIMO_PEDIDO_INICIAL = 14; // piso de la numeración; la app además envía el último PEDIDO del Excel de Dropbox + 1
const COLS = ['PEDIDO','N°','FECHA REGISTRO','FECHA PEDIDO','REQUERIDO EN OBRA','SOLICITANTE','EDIFICIO / ZONA','NIVEL','SECTOR','DETALLE FRENTE',
  'ITEM','CÓDIGO','MATERIAL','CANTIDAD','UNIDAD','FASE','PRIORIDAD','COMENTARIO','OBSERVACIONES GENERALES','ESTADO'];

function hoja_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HOJA);
  if (!sh) {
    sh = ss.insertSheet(HOJA);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold').setBackground('#1f2428').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function ultimo_() {
  const sh = hoja_(), n = sh.getLastRow();
  if (n < 2) return ULTIMO_PEDIDO_INICIAL;
  const v = sh.getRange(2, 2, n - 1, 1).getValues().map(r => Number(r[0]) || 0);
  return Math.max(ULTIMO_PEDIDO_INICIAL, ...v);
}
// Siguiente número: el menor libre desde el mínimo. Un pedido eliminado deja su número libre y se reutiliza.
function siguiente_(minimo) {
  const sh = hoja_(), n = sh.getLastRow();
  const usados = new Set(n < 2 ? [] : sh.getRange(2, 2, n - 1, 1).getValues().map(r => Number(r[0])).filter(Boolean));
  let k = Math.max(ULTIMO_PEDIDO_INICIAL + 1, Number(minimo) || 0);
  while (usados.has(k)) k++;
  return k;
}
const fecha_ = v => v instanceof Date ? Utilities.formatDate(v, 'America/Lima', 'yyyy-MM-dd') : String(v || '');

function pedidos_(max) {
  const sh = hoja_(), n = sh.getLastRow();
  if (n < 2) return [];
  const desde = Math.max(2, n - 600);
  const filas = sh.getRange(desde, 1, n - desde + 1, COLS.length).getValues();
  const m = new Map();
  filas.forEach(r => {
    const num = Number(r[1]); if (!num) return;
    if (!m.has(num)) m.set(num, { num, reg: r[2], fec: fecha_(r[3]), obra: fecha_(r[4]), sol: r[5], edi: r[6], niv: r[7], sec: r[8], det: r[9], obs: r[18], estado: r[19], fase: '', items: [] });
    m.get(num).items.push({ cod: String(r[11] || ''), desc: r[12], qty: r[13], und: r[14], fase: r[15], pri: r[16], com: r[17] });
  });
  return [...m.values()].sort((a, b) => b.num - a.num).slice(0, max);
}

function doGet(e) {
  try { return json_({ ok: true, siguiente: siguiente_(e.parameter.minimo), pedidos: pedidos_(30) }); }
  catch (err) { return json_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const p = JSON.parse(e.postData.contents);
    if (p.accion === 'anular') {
      if (String(p.clave || '') !== CLAVE_ANULAR) return json_({ ok: false, error: 'Clave incorrecta' });
      const sh = hoja_(), n = sh.getLastRow();
      if (n < 2) return json_({ ok: false, error: 'Pedido no encontrado' });
      const nums = sh.getRange(2, 2, n - 1, 1).getValues();
      let c = 0;
      for (let i = nums.length - 1; i >= 0; i--) if (Number(nums[i][0]) === Number(p.num)) { sh.deleteRow(i + 2); c++; }
      SpreadsheetApp.flush();
      return c ? json_({ ok: true, eliminadas: c }) : json_({ ok: false, error: 'Pedido no encontrado' });
    }
    if (!p.items || !p.items.length) return json_({ ok: false, error: 'Pedido sin ítems' });
    const num = siguiente_(p.minimo), ahora = new Date();
    const filas = p.items.map((x, i) => ['PEDIDO ' + String(num).padStart(2, '0'), num, ahora, p.fec || '', p.obra || '', p.sol || '', p.edi || '', p.niv || '', p.sec || '', p.det || '',
      i + 1, x.cod || '', String(x.desc || '').toUpperCase(), x.qty === '' ? '' : Number(x.qty), x.und || '', x.fase || p.fase || '', x.pri || 'Media', x.com || '', p.obs || '', 'SOLICITADO']);
    const sh = hoja_();
    sh.getRange(sh.getLastRow() + 1, 1, filas.length, COLS.length).setValues(filas);
    SpreadsheetApp.flush();
    return json_({ ok: true, num });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
