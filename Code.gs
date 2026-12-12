// CicloRecreoVía Viña del Mar · Informe de Jornada
// Backend Apps Script: guarda el informe en la planilla y las fotos en una carpeta de Drive.

const SHEET_NAME = 'Informes';
const FOLDER_NAME = 'CRV-VDM Informe de Jornada - Fotos';

const PHOTO_COLS = [
  ['fotoGeneral', 'Foto general con harta gente'],
  ['fotoValla1',  'Foto valla o barrera 1'],
  ['fotoValla2',  'Foto valla o barrera 2'],
  ['fotoDesvio1', 'Foto desvío Jorge Montt con 15 Norte 1'],
  ['fotoDesvio2', 'Foto desvío Jorge Montt con 15 Norte 2'],
  ['fotoAutos',   'Foto autos mal estacionados']
];

const HEADERS = [
  'Marca temporal', 'ID informe', 'Fecha', 'Nombre', 'Hora apertura circuito a los autos al finalizar jornada',
  'Control autoridad autos mal estacionados', 'Incidencia importante', 'Detalle incidencia',
  'Problema residentes/clientes San Martín', 'Detalle problema San Martín'
].concat(PHOTO_COLS.map(p => p[1]));

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'foto') return json(guardarFoto(d));
    if (d.action === 'informe') return json(guardarInforme(d));
    return json({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function doGet() {
  return json({ ok: true, msg: 'CRV-VDM Informe de Jornada activo' });
}

function guardarFoto(d) {
  const folder = getFolder_(d.fecha);
  const name = (d.fecha || '') + ' · ' + d.label + ' · ' + d.reportId + '.jpg';
  const blob = Utilities.newBlob(Utilities.base64Decode(d.image), 'image/jpeg', name);
  const file = folder.createFile(blob);
  // Algunas cuentas de Workspace no permiten compartir con "cualquier persona": se intenta y, si no, se deja como está.
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (e1) { try { file.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (e2) {} }
  return { ok: true, url: file.getUrl() };
}

function guardarInforme(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet_();
    const fotos = d.fotos || {};
    const row = [
      new Date(), d.reportId, d.fecha, d.nombre, d.horaApertura,
      d.controlAutos, d.incidencia, d.incidenciaDetalle || '',
      d.problemaSanMartin, d.problemaSanMartinDetalle || ''
    ].concat(PHOTO_COLS.map(p => fotos[p[0]] || ''));
    sh.appendRow(row);
    // Fecha y hora como texto para evitar conversiones de zona horaria
    const r = sh.getLastRow();
    sh.getRange(r, 3).setNumberFormat('@').setValue(formatFecha_(d.fecha));
    sh.getRange(r, 5).setNumberFormat('@').setValue(d.horaApertura);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#f97316').setFontColor('#111111');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getFolder_(fecha) {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const root = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  const sub = fecha || 'sin-fecha';
  const it2 = root.getFoldersByName(sub);
  return it2.hasNext() ? it2.next() : root.createFolder(sub);
}

function formatFecha_(iso) {
  if (!iso) return '';
  const p = iso.split('-');
  return p.length === 3 ? p[2] + '-' + p[1] + '-' + p[0] : iso;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Ejecutar una vez desde el editor para autorizar Drive y crear la hoja
function autorizar() {
  getSheet_();
  getFolder_('prueba');
}
