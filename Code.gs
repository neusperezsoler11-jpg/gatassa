// ============================================================
//  AUTOESCUELA GATASSA — SISTEMA DE TICKETS DE PRÁCTICAS
//  Google Apps Script — Backend
// ============================================================

const CONFIG = {
  SHEET_ID:       '1yYGwMVWhoB7M3IDTKSk5ATBlF5LhMfmfowxBYN0Eo40',
  SECRET_KEY:     'gatassa_secret_2026',
  ADMIN_PASSWORD: 'gatassa',
  ADMIN_NOMBRE:   'Nuria',
  PROFESORES: [
    { nombre: 'Diego Padre', pin: '12345' },
    { nombre: 'Diego Hijo',  pin: '56789' },
  ]
};

const HOJA_TICKETS = 'Tickets';
const HOJA_RESUMEN = 'Resumen Semanal';

// ============================================================
//  ENTRADA — acepta GET y POST
// ============================================================
function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  let data = {};
  try {
    if (e.parameter && e.parameter.data) {
      data = JSON.parse(e.parameter.data);
    } else if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    }
  } catch(_) {}

  let result;
  try {
    switch (data.action) {
      case 'login':          result = handleLogin(data);          break;
      case 'crearTickets':   result = handleCrearTickets(data);   break;
      case 'validarTicket':  result = handleValidarTicket(data);  break;
      case 'obtenerTickets': result = handleObtenerTickets(data); break;
      case 'resumenSemanal': result = handleResumenSemanal(data); break;
      default:               result = { ok: false, error: 'Accion desconocida: ' + data.action };
    }
  } catch (err) {
    result = { ok: false, error: err.toString() };
  }

  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================
//  LOGIN
// ============================================================
function handleLogin(data) {
  const { rol, password, pin, nombre } = data;

  if (rol === 'admin') {
    if (password === CONFIG.ADMIN_PASSWORD)
      return { ok: true, rol: 'admin', nombre: CONFIG.ADMIN_NOMBRE };
    return { ok: false, error: 'Contraseña incorrecta' };
  }

  if (rol === 'profesor') {
    const profe = CONFIG.PROFESORES.find(p => p.nombre === nombre && p.pin === String(pin));
    if (profe) return { ok: true, rol: 'profesor', nombre: profe.nombre };
    return { ok: false, error: 'Nombre o PIN incorrecto' };
  }

  return { ok: false, error: 'Rol no valido' };
}

// ============================================================
//  CREAR TICKETS
// ============================================================
function handleCrearTickets(data) {
  const { alumno, permiso, cantidad, adminPassword } = data;
  if (adminPassword !== CONFIG.ADMIN_PASSWORD) return { ok: false, error: 'No autorizado' };
  if (!alumno || !permiso || !cantidad)         return { ok: false, error: 'Faltan datos' };

  const sheet  = getSheet(HOJA_TICKETS);
  const hoy    = formatFecha(new Date());
  const total  = parseInt(cantidad);
  const tickets = [];

  for (let i = 0; i < total; i++) {
    const id    = generarId();
    const firma = generarFirma(id);

    sheet.appendRow([
      alumno,      // A: Alumno
      permiso,     // B: Permiso
      hoy,         // C: Fecha compra
      total,       // D: Total del lote
      id,          // E: ID del ticket
      'Pendiente', // F: Estado
      '',          // G: Fecha validacion
      '',          // H: Validado por
      firma        // I: Firma (oculta)
    ]);

    tickets.push({ id, qrData: JSON.stringify({ id, firma }) });
  }

  return { ok: true, tickets };
}

// ============================================================
//  VALIDAR TICKET (al escanear QR)
// ============================================================
function handleValidarTicket(data) {
  const { qrData, profesor } = data;
  if (!qrData || !profesor) return { ok: false, error: 'Faltan datos', estado: 'ERROR' };

  let parsed;
  try { parsed = JSON.parse(qrData); }
  catch(_) { return { ok: false, error: 'QR invalido', estado: 'INVALIDO' }; }

  const { id, firma } = parsed;
  if (!id || !firma) return { ok: false, error: 'QR mal formado', estado: 'INVALIDO' };

  if (firma !== generarFirma(id)) {
    return { ok: false, error: 'Ticket falsificado o corrupto', estado: 'INVALIDO' };
  }

  const sheet = getSheet(HOJA_TICKETS);
  const datos = sheet.getDataRange().getValues();
  const ahora = Utilities.formatDate(new Date(), 'Europe/Madrid', 'dd/MM/yyyy HH:mm');

  for (let i = 1; i < datos.length; i++) {
    if (String(datos[i][4]) === String(id)) {
      if (datos[i][5] === 'Usado') {
        return {
          ok: false,
          estado:   'YA_USADO',
          alumno:   datos[i][0],
          permiso:  datos[i][1],
          fechaUso: datos[i][6],
          profesor: datos[i][7],
          error: 'Este ticket ya fue utilizado'
        };
      }
      const fila = i + 1;
      sheet.getRange(fila, 6).setValue('Usado');
      sheet.getRange(fila, 7).setValue(ahora);
      sheet.getRange(fila, 8).setValue(profesor);
      actualizarResumenSemanal();
      return { ok: true, estado: 'VALIDADO', alumno: datos[i][0], permiso: datos[i][1] };
    }
  }

  return { ok: false, error: 'Ticket no encontrado', estado: 'NO_ENCONTRADO' };
}

// ============================================================
//  OBTENER TICKETS (historial admin)
// ============================================================
function handleObtenerTickets(data) {
  if (data.adminPassword !== CONFIG.ADMIN_PASSWORD) return { ok: false, error: 'No autorizado' };

  const datos = getSheet(HOJA_TICKETS).getDataRange().getValues().slice(1);
  const tickets = datos.map(f => ({
    alumno:   f[0], permiso: f[1], fecha:   f[2],
    total:    f[3], id:      f[4], estado:  f[5],
    fechaUso: f[6], profesor:f[7]
  }));

  return { ok: true, tickets };
}

// ============================================================
//  RESUMEN SEMANAL
// ============================================================
function handleResumenSemanal(data) {
  if (data.adminPassword !== CONFIG.ADMIN_PASSWORD) return { ok: false, error: 'No autorizado' };
  actualizarResumenSemanal();
  const filas = getSheet(HOJA_RESUMEN).getDataRange().getValues();
  return { ok: true, filas };
}

function actualizarResumenSemanal() {
  const datos = getSheet(HOJA_TICKETS).getDataRange().getValues().slice(1);
  const resumen = {};

  datos.forEach(f => {
    if (f[5] !== 'Usado' || !f[6] || !f[7]) return;
    const partes = String(f[6]).split('/');
    if (partes.length < 3) return;
    const fecha   = new Date(partes[2].split(' ')[0], parseInt(partes[1]) - 1, parseInt(partes[0]));
    const lunes   = getLunes(fecha);
    const domingo = new Date(lunes); domingo.setDate(domingo.getDate() + 6);
    const semana  = formatFecha(lunes) + ' — ' + formatFecha(domingo);
    const clave   = semana + '||' + f[7];
    resumen[clave] = (resumen[clave] || 0) + 1;
  });

  const rSheet = getSheet(HOJA_RESUMEN);
  rSheet.clearContents();
  rSheet.appendRow(['Semana', 'Profesor', 'Tickets Validados']);
  rSheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#1a73e8').setFontColor('white');

  Object.keys(resumen).sort().forEach(clave => {
    const [semana, profesor] = clave.split('||');
    rSheet.appendRow([semana, profesor, resumen[clave]]);
  });
}

// ============================================================
//  INICIALIZAR HOJAS (ejecutar UNA VEZ manualmente)
// ============================================================
function inicializarHojas() {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);

  let hT = ss.getSheetByName(HOJA_TICKETS) || ss.insertSheet(HOJA_TICKETS);
  hT.clearContents();
  hT.appendRow(['Alumno','Permiso','Fecha Compra','Total Lote','ID Ticket','Estado','Fecha Validacion','Validado por','Firma']);
  hT.getRange(1,1,1,9).setFontWeight('bold').setBackground('#34a853').setFontColor('white');
  hT.setColumnWidth(9, 1);
  hT.hideColumns(9);

  let hR = ss.getSheetByName(HOJA_RESUMEN) || ss.insertSheet(HOJA_RESUMEN);
  hR.clearContents();
  hR.appendRow(['Semana','Profesor','Tickets Validados']);
  hR.getRange(1,1,1,3).setFontWeight('bold').setBackground('#1a73e8').setFontColor('white');

  Logger.log('Hojas inicializadas correctamente');
}

// ============================================================
//  UTILIDADES
// ============================================================
function getSheet(nombre) {
  const ss = SpreadsheetApp.openById(CONFIG.SHEET_ID);
  return ss.getSheetByName(nombre) || ss.insertSheet(nombre);
}

function generarId() {
  const ts   = new Date().getTime().toString(36).toUpperCase();
  const rand = Math.random().toString(36).substr(2, 4).toUpperCase();
  return 'TKT-' + ts + '-' + rand;
}

function generarFirma(id) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    id + CONFIG.SECRET_KEY
  );
  return bytes.slice(0, 8).map(b => (b & 0xFF).toString(16).padStart(2,'0')).join('').toUpperCase();
}

function getLunes(fecha) {
  const d   = new Date(fecha);
  const dia = d.getDay();
  d.setDate(d.getDate() - dia + (dia === 0 ? -6 : 1));
  return d;
}

function formatFecha(fecha) {
  return Utilities.formatDate(fecha, 'Europe/Madrid', 'dd/MM/yyyy');
}
