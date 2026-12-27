/**
 * Rechazos desde la guardia · Instituto Lanari
 * Corre en la cuenta institucional (franzosi.ricardo@lanari.uba.ar).
 *
 * - Lee todos los días los mails de guardia@lanari.uba.ar que dicen "rechazo".
 * - Agrega una fila por rechazo a la hoja "Rechazos guardia Lanari" (pestaña RECHAZOS).
 * - Si llega una anulación, marca el rechazo original como "Anulado".
 * - Lo que no puede interpretar con seguridad queda con Estado "A revisar".
 * - No modifica la bandeja: no marca como leído ni etiqueta. Registra los mails procesados en PROCESADOS.
 *
 * Puesta en marcha (una vez): ejecutar `instalar`. Crea la hoja (si no existe), carga la base
 * histórica de SEED, la comparte en modo lectura con el lector del panel y programa el disparador diario.
 */

const RCFG = {
  NOMBRE_HOJA: 'Rechazos guardia Lanari',
  REMITENTE: 'guardia@lanari.uba.ar',
  LECTOR_PANEL: 'ricardofranzosi@gmail.com', // cuenta que publica el panel (solo lectura)
  HORA_DIARIA: 7,
  VENTANA_DIAS: 10,
  ENCABEZADO: ['N°', 'Fecha', 'Hora', 'Mes', 'Paciente', 'DNI', 'N° beneficio PAMI', 'Tipo', 'Categoría de motivo',
    'Motivo del rechazo', 'Diagnóstico', 'Dónde aguardaba', 'Estado', 'Observación', 'Mail'],
};

// Base histórica: archivo depurado en Drive (xlsx, pestaña "Rechazos"). Se importa una sola vez en `instalar`.
const SEED_FILE_ID = PropertiesService.getScriptProperties().getProperty('SEED_FILE_ID') || ''; // base inicial (ya importada); el ID no se publica

/* ================= Instalación ================= */
function instalar() {
  const props = PropertiesService.getScriptProperties();
  let ss = props.getProperty('SHEET_ID') ? SpreadsheetApp.openById(props.getProperty('SHEET_ID')) : null;
  if (!ss) {
    ss = SpreadsheetApp.create(RCFG.NOMBRE_HOJA);
    props.setProperty('SHEET_ID', ss.getId());
    const sh = ss.getSheets()[0];
    sh.setName('RECHAZOS');
    sh.getRange(1, 1, 1, RCFG.ENCABEZADO.length).setValues([RCFG.ENCABEZADO]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('dd/mm/yyyy');
    sh.getRange('C:C').setNumberFormat('@');
    const pr = ss.insertSheet('PROCESADOS');
    pr.getRange(1, 1, 1, 4).setValues([['ID mail', 'Fecha mail', 'Resultado', 'Detalle']]).setFontWeight('bold');
    sh.getRange('F:G').setNumberFormat('@');
    if (SEED_FILE_ID) importarBase_(sh, props);
  }
  try { ss.addViewer(RCFG.LECTOR_PANEL); } catch (e) { console.warn('No se pudo compartir: ' + e); }
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'procesar').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('procesar').timeBased().everyDays(1).atHour(RCFG.HORA_DIARIA).create();
  console.log('Hoja: ' + ss.getUrl());
  return ss.getUrl();
}

/** Importa la base histórica desde el xlsx depurado (convierte una copia temporal a Hojas de cálculo). */
function importarBase_(sh, props) {
  DriveApp.getFileById(SEED_FILE_ID); // verifica acceso (y pide el permiso de Drive)
  const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + SEED_FILE_ID + '/copy', {
    method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: JSON.stringify({ name: 'tmp rechazos base', mimeType: 'application/vnd.google-apps.spreadsheet' }) });
  const tmpId = JSON.parse(r.getContentText()).id;
  try {
    const src = SpreadsheetApp.openById(tmpId).getSheetByName('Rechazos');
    const n = src.getLastRow() - 1;
    if (n > 0) {
      const vals = src.getRange(2, 1, n, 15).getValues();
      const disp = src.getRange(2, 1, n, 15).getDisplayValues();
      const links = src.getRange(2, 15, n, 1).getRichTextValues().map(x => x[0].getLinkUrl() || '');
      const tz = Session.getScriptTimeZone();
      let corte = '';
      const filas = vals.map((v, i) => ({ v, d: disp[i], l: links[i] })).filter(x => x.v[0] !== '' && x.v[0] !== null).map(({ v, d, l }) => {
        const hm = String(d[2] || '').match(/(\d{1,2}):(\d{2})/);
        const hora = hm ? hm[1].padStart(2, '0') + ':' + hm[2] : '';
        const f = v[1] instanceof Date ? v[1] : null;
        const clave = f ? Utilities.formatDate(f, tz, 'yyyy-MM-dd') + 'T' + hora : '';
        if (clave > corte) corte = clave;
        return [v[0], f || v[1], hora, v[3], v[4], d[5], d[6], v[7], v[8], v[9], v[10], v[11], v[12], v[13], l || ''];
      });
      sh.getRange(2, 1, filas.length, 15).setValues(filas);
      props.setProperty('CORTE', corte);
    }
  } finally { DriveApp.getFileById(tmpId).setTrashed(true); }
}

/** Vuelve a cargar la base histórica (borra las filas actuales de RECHAZOS y PROCESADOS). */
function reimportarBase() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  const sh = ss.getSheetByName('RECHAZOS'), pr = ss.getSheetByName('PROCESADOS');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 15).clearContent();
  if (pr.getLastRow() > 1) pr.getRange(2, 1, pr.getLastRow() - 1, 4).clearContent();
  sh.getRange('C:C').setNumberFormat('@'); sh.getRange('F:G').setNumberFormat('@');
  importarBase_(sh, props);
  console.log('Corte: ' + props.getProperty('CORTE'));
}

/* ================= Proceso diario ================= */
function procesar() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otro proceso de rechazos está en curso');
  try { return procesarSeguro_(); } finally { lock.releaseLock(); }
}
function procesarSeguro_() {
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  const sh = ss.getSheetByName('RECHAZOS'), pr = ss.getSheetByName('PROCESADOS');
  const tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  const corte = props.getProperty('CORTE') || '';
  const hechos = new Set(pr.getLastRow() > 1 ? pr.getRange(2, 1, pr.getLastRow() - 1, 3).getValues().filter(r => r[2] !== 'Error').map(r => String(r[0])) : []);
  // Leer todos los avisos del remitente: "Rechazo" no siempre figura en el asunto.
  const q = 'from:' + RCFG.REMITENTE + ' newer_than:' + RCFG.VENTANA_DIAS + 'd';
  const msgs = [], vistos = new Set();
  for (let offset = 0; ; offset += 100) {
    const threads = GmailApp.search(q, offset, 100);
    threads.forEach(th => th.getMessages().forEach(m => {
      if (!esRemitenteGuardia_(m.getFrom())) return;
      const id = m.getId();
      if (hechos.has(id) || vistos.has(id)) return;
      vistos.add(id);
      const clave = Utilities.formatDate(m.getDate(), tz, "yyyy-MM-dd'T'HH:mm");
      if (corte && clave <= corte) return;
      msgs.push({ m, th, clave });
    }));
    if (threads.length < 100) break;
  }
  // Usar el instante real, no el orden lexicográfico de minutos iguales.
  msgs.sort((a, b) => a.m.getDate() - b.m.getDate());
  const log = [];
  msgs.forEach(({ m, th, clave }) => {
    let res;
    try { res = procesarMensaje_(m, th, sh, tz); } catch (e) { res = ['Error', String(e)]; }
    log.push([m.getId(), clave, res[0], res[1] || '']);
  });
  if (log.length) pr.getRange(pr.getLastRow() + 1, 1, log.length, 4).setValues(log);
  // Intentar de nuevo los avisos que no encontraron original al recibirse.
  reconciliarAnulacionesPendientes_(sh, tz);
  return log.length;
}

function procesarMensaje_(m, th, sh, tz) {
  const asunto = m.getSubject() || th.getFirstMessageSubject() || '';
  const cuerpo = limpiarCuerpo_(m.getPlainBody() || '');
  const texto = (asunto + ' \n ' + cuerpo);
  const low = sinAcentos_(texto.toLowerCase());
  const fecha = m.getDate();
  const url = 'https://mail.google.com/mail/u/0/#all/' + m.getId();

  // Una notificación de anulación NO es un nuevo rechazo. Los avisos no
  // resueltos quedan en RECHAZOS para revisión, pero jamás como vigentes.
  if (esAvisoAnulacion_(asunto, cuerpo)) {
    const d = datosAnulacion_(asunto, cuerpo);
    const filas = esAnulacionEfectiva_(asunto, cuerpo) ? buscarOriginalesAnulacion_(sh, m, th, d, tz) : [];
    if (filas.length) {
      aplicarAnulacion_(sh, filas, fecha, tz, m.getId());
      return ['Anulación aplicada', 'fila(s) ' + filas.join(', ')];
    }
    agregar_(sh, fecha, tz, { paciente: d.paciente, dni: d.dni, ben: d.ben, tipo: 'Anulación', cat: 'No especificado', motivo: 'Anulación sin vínculo inequívoco con el original', estado: 'A revisar', obs: cuerpo.slice(0, 200), url });
    return ['Anulación a revisar', 'Vínculo pendiente'];
  }
  if (!/rechaz|rchaz|\brc\b/.test(low)) return ['Ignorado', 'no es rechazo'];

  const d = extraer_(asunto, cuerpo);
  // Un mismo identificador el mismo día es un reenvío, aun si el nombre
  // contiene errores ortográficos o el original ya fue anulado.
  if (esDuplicado_(sh, d, fecha, tz)) return ['Duplicado', 'Mismo identificador y día'];
  const dudoso = !d.paciente || d.cat === 'No especificado';
  agregar_(sh, fecha, tz, { ...d, estado: dudoso ? 'A revisar' : 'Vigente', obs: dudoso ? cuerpo.slice(0, 200) : '', url });
  return [dudoso ? 'A revisar' : 'Agregado', d.paciente];
}

/**
 * Ejecutar a mano: completa "Dónde aguardaba" en las filas que lo tienen vacío,
 * releyendo el mail original (columna Mail) con la extracción actual. No toca nada más.
 */
function completarDonde() {
  const sh = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName('RECHAZOS');
  const v = sh.getDataRange().getValues();
  const h = v.findIndex(r => r.indexOf('Dónde aguardaba') >= 0);
  const cD = v[h].indexOf('Dónde aguardaba'), cM = v[h].indexOf('Mail');
  let n = 0;
  for (let i = h + 1; i < v.length; i++) {
    if (String(v[i][cD]).trim() || !v[i][cM]) continue;
    const id = String(v[i][cM]).split('/').pop();
    try {
      const msgs = GmailApp.getThreadById(id).getMessages();
      for (const m of msgs) {
        const d = extraer_(m.getSubject(), limpiarCuerpo_(m.getPlainBody()));
        if (d.donde) { sh.getRange(i + 1, cD + 1).setValue(d.donde); n++; console.log(v[i][4] + ' → ' + d.donde); break; }
      }
    } catch (e) { console.warn('Fila ' + (i + 1) + ': ' + e); }
  }
  console.log('Completadas: ' + n);
}

/* ================= Extracción ================= */
function extraer_(asunto, cuerpo) {
  const t = cuerpo.replace(/\s+/g, ' ').replace(/\b(Dr|Dra|Sr|Sra|Nro|N)\.\s*/g, '$1 ');
  const low = sinAcentos_(t.toLowerCase());
  const lowAs = sinAcentos_(asunto.toLowerCase());
  let paciente = '';
  let m = t.match(/\b(?:paciente|pcte\.?|pte\.?)\s*:?\s+([A-Za-zÁÉÍÓÚÜÑáéíóúüñ' ,.-]+?)(?=\s*(?:,|\.|;|\bcon\b|\bDNI\b|\bafiliad|\bbenef|\bNro\b|\bN°|\bpor\b|\bel mismo\b|\bla misma\b|\bque\b|\bdx\b|\bquien\b|$))/i);
  if (m) {
    let nom = m[1].trim();
    const resto = t.slice(m.index + m[0].length).match(/^,\s*([A-ZÁÉÍÓÚÜÑ][a-záéíóúüñ]+(?:\s+[A-ZÁÉÍÓÚÜÑ][a-záéíóúüñ]+){0,2})(?=\s*(?:,|\.|;|\bcon\b|\bDNI\b|\bafiliad|\bbenef|\bpor\b|\bdx\b|$))/i);
    if (resto && !/^(?:dni|benef|afiliad|por|con|dx|diagn|se|aguarda|quien)\b/i.test(resto[1])) nom += ', ' + resto[1];
    if (!/^(que|el|se|en|para|con)\b/i.test(nom)) paciente = titulo_(nom);
  }
  if (!paciente) paciente = titulo_(apellidoAsunto_(asunto));
  const dni = (t.match(/\bDNI\s*(?:N[°º]?|nro\.?)?\s*:?\s*([\d.]{6,11})/i) || [])[1];
  const b = t.match(/\b(\d{9,14})\s*\/\s*(\d{2,3})\b/) || t.match(/\b(?:benef\w*|afiliad\w*|beneficiari\w*)\s*(?:N[°º]?|nro)?\s*:?\s*(\d{9,16})(?:\s+(\d{2,3})\b)?/i);
  const ben = b ? b[1] + (b[2] ? '/' + b[2] : '') : '';
  const dx = (t.match(/\b(?:dx|diagn[oó]stico(?:\s+de)?)\s*:?\s*([^.;,\n]{3,80})/i) || [])[1];
  // Lugar donde aguarda: "aguarda en", "espera en", "se encuentra en", "permanece en", "aguarda en: …" (hasta el punto)
  let donde = (t.match(/\b(?:aguarda(?:ndo)?|espera(?:ndo)?|se encuentra|permanece|esta|está|ubicad[oa])\s+en\s*:?\s+(?:la |el |su )?([^.;\n]{3,120}?)(?=\s+(?:dx|con dx|por|con diagn)\b|\s+--|\s+secretar[ií]a de guardia|[.;\n]|$)/i) || [])[1];
  if (donde) donde = donde.replace(/,\s*(?:dx|diagn).*$/i, '').replace(/\s+(?:saludos|atte\.?|atentamente|gracias|muchas gracias)\b.*$/i, '');
  // Tipo
  const tipo = /ambulancia/.test(lowAs) && !/derivacion/.test(lowAs) || /rechazo de ambulancia/.test(low) ? 'Rechazo de ambulancia'
    : /derivacion/.test(lowAs) || /derivacion/.test(low) ? 'Rechazo + pedido de derivación' : 'Rechazo conformado';
  // Motivo
  const cama = /(falta|faltas|sin|no contar con|no cuenta con|no hay|no tener|no disponer de)[^.]{0,40}cama/.test(low) || /camas? disponibles?/.test(low) && /no /.test(low);
  const areas = [];
  if (/(uti|terapia intensiva|unidad de terapia)/.test(low)) areas.push('UTI');
  if (/sala general/.test(low)) areas.push('sala general');
  if (/guardia externa/.test(low)) areas.push('guardia externa');
  const tomo = /tomograf/.test(low);
  const esp = low.match(/(?:falta de|sin|no contar con|no hay)\s+(?:medico\s+)?(traumatolog\w*|otorrino\w*|psiquiatr\w*|ginecolog\w*|cirujan\w*|urolog\w*|neurolog\w*|neurocirujan\w*|oftalmolog\w*|especialista\w*|cardiolog\w*|medico\s+\w+)/);
  const insumo = /(insumo|instrumental|material|equipamiento|protesis|caja quirurgica|elemento)/.test(low);
  const quirofano = /quirofano/.test(low);
  let cat = 'No especificado', motivo = '';
  if (cama && !(tomo && low.indexOf('tomograf') < low.search(/cama/))) {
    cat = 'Falta de camas';
    motivo = areas.length === 0 ? 'Falta de camas en la institución' : 'Falta de camas en ' + areas.join(' y ');
    if (tomo) motivo = 'Falta de camas y sin tomógrafo';
  } else if (tomo) { cat = 'Sin tomógrafo'; motivo = cama ? 'Sin tomógrafo y sin camas' + (areas.length ? ' en ' + areas.join(' y ') : '') : 'Sin tomógrafo disponible'; }
  else if (esp) { cat = 'Falta de especialista de guardia'; motivo = 'Sin ' + esp[1] + ' de guardia'; }
  else if (quirofano) { cat = 'Instrumental / insumos / equipamiento'; motivo = 'Sin quirófano disponible'; }
  else if (insumo) { cat = 'Instrumental / insumos / equipamiento'; motivo = 'Falta de instrumental / insumos / equipamiento'; }
  else if (/ascensor/.test(low)) { cat = 'Ascensor inhabilitado'; motivo = 'Ascensor inhabilitado'; }
  else if (/complejidad/.test(low)) { cat = 'Falta de complejidad'; motivo = 'Falta de complejidad'; }
  else if (/(sin|falta de|no contar con|no cuenta con|no hay) ambulancia/.test(low)) { cat = 'Sin ambulancia'; motivo = 'Sin ambulancia'; }
  else motivo = 'No especificado en el mail';
  if (donde) {
    donde = donde.trim();
    if (/^(ambulancia|movil|móvil)/i.test(donde)) donde = 'Ambulancia ' + donde.replace(/^(la |el )?(ambulancia|movil|móvil)\s*/i, '').trim();
    donde = donde.charAt(0).toUpperCase() + donde.slice(1);
  }
  return { paciente, dni: dni ? dni.replace(/\D/g, '') : '', ben: ben || '', tipo, cat, motivo, dx: dx ? capital_(dx.trim()) : 'No consignado', donde: donde || '' };
}

/* ================= Hoja ================= */
function agregar_(sh, fecha, tz, d) {
  const last = sh.getLastRow();
  const n = last > 1 ? (Number(sh.getRange(last, 1).getValue()) || last - 1) + 1 : 1;
  const dia = new Date(Utilities.formatDate(fecha, tz, 'yyyy/MM/dd'));
  sh.appendRow([n, dia, Utilities.formatDate(fecha, tz, 'HH:mm'), Number(Utilities.formatDate(fecha, tz, 'M')), d.paciente || '', d.dni || '', d.ben || '',
    d.tipo || '', d.cat || '', d.motivo || '', d.dx || '', d.donde || '', d.estado || 'Vigente', d.obs || '', d.url || '']);
}
/* ================= Identidad, estado y anulaciones ================= */
function normalTexto_(s) { return sinAcentos_(String(s || '').toLowerCase()).replace(/\s+/g, ' ').trim(); }
function esRemitenteGuardia_(s) {
  const m = String(s || '').trim().toLowerCase().match(/<([^<>]+)>$/);
  return (m ? m[1] : String(s || '').trim().toLowerCase()) === RCFG.REMITENTE;
}
function esAvisoAnulacion_(asunto, cuerpo) {
  const a = normalTexto_(asunto).replace(/^(?:(?:re|rv|fw|fwd):\s*)+/, '');
  const c = normalTexto_(cuerpo);
  const cancel = /\b(?:anulacion|anul[ao]d[oa]s?|anulamos|anulan|anulo|anula|anular|cancelacion|cancelad[oa]s?|cancelamos|se cancela|dejar sin efecto|sin efecto)\b/;
  const referido = /\b(?:rechaz\w*|rchaz\w*|rc)\s+(?:anulad\w*|cancelad\w*|sin efecto)\b|\b(?:anul\w*|cancel\w*|sin efecto)\s+(?:(?:el|la|de|del)\s+)*(?:rechaz\w*|rchaz\w*|rc)\b/;
  const inicio = /^(?:buen(?:os|as)?\s+(?:dia|dias|tardes|noches)[,. ]*)?(?:se\s+)?(?:anul|cancel)/;
  // Distinguir "se anula", "Rechazo anulado" o "anulamos el rechazo"
  // de un mero motivo, p. ej. el rechazo por cancelación de ambulancia.
  return referido.test(a) || referido.test(c) || inicio.test(a) ||
    (cancel.test(c) && inicio.test(c) && /rechaz|rchaz|\brc\b/.test(a + ' ' + c)) ||
    (/^anulad[oa]s?\s*[.!]?$/.test(c) && /rechaz|rchaz|\brc\b/.test(a));
}
function esAnulacionEfectiva_(asunto, cuerpo) {
  const c = normalTexto_(cuerpo);
  // No convertir una consulta, pedido futuro o negación en una anulación.
  const a = normalTexto_(asunto);
  if (/\b(?:no\s+(?:se\s+)?(?:anul\w*|cancel\w*)|pendiente(?:\s+de)?\s+anul\w*|solicit\w*\s+(?:la\s+)?anulacion|pedido\s+de\s+anulacion|(?:por favor|debe\w*)\s+anular|se\s+anulara)\b/.test(a + ' ' + c)) return false;
  return esAvisoAnulacion_(asunto, cuerpo) && !/\b(?:no\s+(?:se\s+)?anul\w*|no\s+cancel\w*)\b/.test(c);
}
function idRech_(s, lo, hi) { const d = String(s || '').replace(/\D/g, ''); return d.length >= lo && d.length <= hi ? d : ''; }
function tokensNombre_(s) {
  const ruido = new Set(['rechazo', 'rechazos', 'rc', 'caba', 'lanari', 'lanri', 'lanaro', 'pami', 'anulacion', 'anulado', 'anulada', 'anula', 'anulamos', 'anular', 'cancelado', 'cancelacion', 'paciente', 'pte', 'sr', 'sra', 'la', 'el', 'de', 'del', 'para', 'por', 'con', 'confirmado', 'conformado', 'guardia', 'derivacion', 'urgente', 'ambulancia', 'no', 'internacion', 'internado', 'internada', 'recibido', 'recibida']);
  return normalTexto_(s).replace(/[^a-z ]/g, ' ').split(/\s+/).filter(w => w && !ruido.has(w)).sort();
}
function nombreComparable_(s) { const t = tokensNombre_(s); return t.length >= 2 ? t.join(' ') : ''; }
function mismaIdentidad_(a, b) {
  const ad = idRech_(a.dni, 6, 9), bd = idRech_(b.dni, 6, 9);
  if (ad && bd) return ad === bd;
  const ab = idRech_(a.ben, 9, 17), bb = idRech_(b.ben, 9, 17);
  if (ab && bb) return ab === bb;
  const an = nombreComparable_(a.paciente), bn = nombreComparable_(b.paciente);
  return !!an && an === bn;
}
function datosAnulacion_(asunto, cuerpo) {
  const d = extraer_(asunto, cuerpo), c = String(cuerpo || '').replace(/\s+/g, ' ');
  // "anulamos el rechazo de ...", "anulación de rechazo del paciente ..." y
  // "anulamos ..." cuando el rechazo se identifica en el asunto.
  const m = c.match(/\b(?:anul(?:aci[oó]n|amos|aron|ado|ada|a|o|ar)|cancel(?:aci[oó]n|amos|ado|ada|a))\s+(?:(?:el|la|del|de)\s+)*(?:(?:rechazo|rc)\s+)?(?:(?:el|la|del|de)\s+)*(?:(?:paciente|pte\.?|sr\.?|sra\.?)\s+)?([A-Za-zÁÉÍÓÚÜÑáéíóúüñ' -]{3,60}?)(?=\s*(?:[,.;]|\bdni\b|\bafiliad|\bbenef|\bpor\b|\bque\b|\blo\b|\bla\b|\bse\b|\bingres|\binternad|\brecib|$))/i);
  const asp = apellidoAsunto_(asunto);
  const nombres = [d.paciente, asp, m && m[1]].map(x => String(x || '').trim()).filter(x => tokensNombre_(x).length);
  return { ...d, paciente: (m && tokensNombre_(m[1]).length ? titulo_(m[1]) : nombres[0]) || '', nombres };
}
function horaFechaFila_(r, tz) {
  const f = r[1];
  if (!(f instanceof Date) || isNaN(f)) return '';
  const d = Utilities.formatDate(f, tz, 'yyyy-MM-dd');
  const h = String(r[2] || '').match(/^(\d{1,2}):(\d{2})/);
  return d + 'T' + (h ? h[1].padStart(2, '0') + ':' + h[2] : '00:00');
}
/** Función pura: no inventa vínculo si hay varios pacientes/fechas posibles. */
function seleccionarAnulacion_(filas, datos, clave, idsHilo) {
  const ids = new Set(idsHilo || []), instante = Date.parse(clave + ':00Z');
  const cands = filas.filter(f => f.tipo !== 'aviso' && f.clave && f.clave <= clave);
  const recientes = cands.filter(f => {
    const dias = (instante - Date.parse(f.clave + ':00Z')) / 864e5;
    return dias >= 0 && dias <= 15;
  });
  const conflict = f => {
    const ad = idRech_(datos.dni, 6, 9), bd = idRech_(f.dni, 6, 9);
    if (ad && bd) return ad !== bd;
    const ab = idRech_(datos.ben, 9, 17), bb = idRech_(f.ben, 9, 17);
    return ab && bb && ab !== bb;
  };
  const porHilo = cands.filter(f => f.mail && ids.has(f.mail) && !conflict(f));
  const porId = recientes.filter(f => {
    if (conflict(f)) return false;
    const ad = idRech_(datos.dni, 6, 9), bd = idRech_(f.dni, 6, 9);
    const ab = idRech_(datos.ben, 9, 17), bb = idRech_(f.ben, 9, 17);
    return !!((ad && bd && ad === bd) || (ab && bb && ab === bb));
  });
  const candidatos = (datos.nombres || []).map(tokensNombre_).filter(t => t.length);
  const porNombre = recientes.filter(f => {
    if (conflict(f)) return false;
    const ft = tokensNombre_(f.paciente);
    return candidatos.some(t => t.every(w => ft.includes(w)) &&
      (t.length >= 2 || (instante - Date.parse(f.clave + ':00Z')) / 864e5 <= 2));
  });
  const masFuertes = porHilo.length ? porHilo : porId.length ? porId : porNombre;
  // Incluso con el hilo, no elegir entre distintas fechas salvo que se
  // identifique exactamente un original. Los duplicados de esa jornada se anulan juntos.
  const dias = [...new Set(masFuertes.map(f => f.clave.slice(0, 10)))];
  if (dias.length !== 1 || !masFuertes.length) return [];
  const base = masFuertes[0];
  if (masFuertes.length > 1 && !masFuertes.every(f => f === base || mismaIdentidad_(base, f))) return [];
  return cands.filter(f => f === base || (f.clave.slice(0, 10) === dias[0] && mismaIdentidad_(base, f))).map(f => f.fila);
}
function buscarOriginalesAnulacion_(sh, m, th, d, tz) {
  const n = sh.getLastRow(); if (n < 2) return [];
  const clave = Utilities.formatDate(m.getDate(), tz, "yyyy-MM-dd'T'HH:mm");
  const ids = th.getMessages().filter(x => x.getId() !== m.getId() && x.getDate() <= m.getDate()).map(x => x.getId());
  if (typeof th.getId === 'function') ids.push(th.getId());
  const vals = sh.getRange(2, 1, n - 1, 15).getValues();
  const filas = vals.map((r, i) => ({ fila: i + 2, clave: horaFechaFila_(r, tz), paciente: r[4], dni: r[5], ben: r[6],
    tipo: /^(?:anul|cancelaci)/.test(normalTexto_(r[7])) ? 'aviso' : 'original', mail: String(r[14] || '').split('/').pop() }));
  return seleccionarAnulacion_(filas, d, clave, ids);
}
function aplicarAnulacion_(sh, filas, fecha, tz, idMail) {
  const sello = 'Anulado por mail del ' + Utilities.formatDate(fecha, tz, 'dd/MM/yyyy HH:mm');
  const ref = 'https://mail.google.com/mail/u/0/#all/' + idMail;
  filas.forEach(fila => {
    const rg = sh.getRange(fila, 13, 1, 2), v = rg.getValues()[0];
    if (normalTexto_(v[0]) === 'anulado') return;
    rg.setValues([['Anulado', [String(v[1] || '').trim(), sello + ' · ' + ref].filter(Boolean).join(' | ')]]);
  });
}
/** Reintento no destructivo: conserva avisos y los enlaza si el original aparece. */
function reconciliarAnulacionesPendientes_(sh, tz) {
  const n = sh.getLastRow(); if (n < 2) return 0;
  const vals = sh.getRange(2, 1, n - 1, 15).getValues();
  let total = 0;
  vals.forEach((r, i) => {
    if (!/^(?:anul|cancelaci)/.test(normalTexto_(r[7])) || !/revisar/.test(normalTexto_(r[12]))) return;
    const id = String(r[14] || '').split('/').pop(); if (!id) return;
    try {
      const m = GmailApp.getMessageById(id), th = m.getThread();
      if (!esRemitenteGuardia_(m.getFrom())) return;
      const asunto = m.getSubject() || th.getFirstMessageSubject() || '', cuerpo = limpiarCuerpo_(m.getPlainBody() || '');
      if (!esAnulacionEfectiva_(asunto, cuerpo)) return;
      const filas = buscarOriginalesAnulacion_(sh, m, th, datosAnulacion_(asunto, cuerpo), tz);
      if (!filas.length) return;
      aplicarAnulacion_(sh, filas, m.getDate(), tz, m.getId());
      sh.getRange(i + 2, 13, 1, 2).setValues([['Anulado', [String(r[13] || '').trim(), 'Aviso de anulación vinculado a fila(s) ' + filas.join(', ')].filter(Boolean).join(' | ')]]);
      total++;
    } catch (e) { console.warn('Anulación pendiente en fila ' + (i + 2)); }
  });
  return total;
}
function reconciliarAnulacionesPendientes() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otro proceso de rechazos está en curso');
  try {
    const sh = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName('RECHAZOS');
    const n = reconciliarAnulacionesPendientes_(sh, Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires');
    console.log('Avisos de anulación vinculados: ' + n);
    return n;
  } finally { lock.releaseLock(); }
}
function esDuplicado_(sh, d, fecha, tz) {
  const n = sh.getLastRow(); if (n < 2) return false;
  const hoy = Utilities.formatDate(fecha, tz, 'yyyy-MM-dd');
  const vals = sh.getRange(2, 1, n - 1, 13).getValues();
  return vals.some(r => !/^(?:anul|cancelaci)/.test(normalTexto_(r[7])) && r[1] instanceof Date &&
    Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') === hoy && mismaIdentidad_(d, { paciente: r[4], dni: r[5], ben: r[6] }));
}

/**
 * Ejecutar a mano: revisa TODOS los mails de guardia desde DESDE (no solo los últimos días) y busca
 * rechazos que no estén en la hoja (por ejemplo, los que faltaban en la base histórica).
 * - auditarHistorico(): solo informa en el registro de ejecución (no escribe nada).
 * - recuperarFaltantes(): agrega los faltantes y los anota en PROCESADOS como "Recuperado".
 * Se considera ya cargado si hay una fila con el mismo DNI o el mismo apellido entre el día anterior y el siguiente.
 */
function auditarHistorico() { return revisarHistorico_(false); }
function recuperarFaltantes() { return revisarHistorico_(true); }
function revisarHistorico_(escribir, filtro) {
  const DESDE = '2026/01/01';
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  const sh = ss.getSheetByName('RECHAZOS'), pr = ss.getSheetByName('PROCESADOS');
  const tz = Session.getScriptTimeZone() || 'America/Argentina/Buenos_Aires';
  const hechos = new Set(pr.getLastRow() > 1 ? pr.getRange(2, 1, pr.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : []);
  const filas = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 13).getValues() : [];
  const dia = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const cargado = (d, fecha) => filas.some(r => r[1] instanceof Date && dia(r[1]) === dia(fecha) &&
    !/^(?:anul|cancelaci)/.test(normalTexto_(r[7])) && mismaIdentidad_(d, { paciente: r[4], dni: r[5], ben: r[6] }));
  const q = 'from:' + RCFG.REMITENTE + ' after:' + DESDE;
  const faltan = [], vistos = new Set();
  for (let ini = 0; ; ini += 100) {
    const ths = GmailApp.search(q, ini, 100); if (!ths.length) break;
    ths.forEach(th => th.getMessages().forEach(m => {
      if (vistos.has(m.getId()) || hechos.has(m.getId())) return; vistos.add(m.getId());
      if (!esRemitenteGuardia_(m.getFrom()) || m.getDate() < new Date(DESDE)) return;
      const asunto = m.getSubject() || th.getFirstMessageSubject() || '';
      const cuerpo = limpiarCuerpo_(m.getPlainBody() || '');
      const low = sinAcentos_((asunto + ' \n ' + cuerpo).toLowerCase());
      if (esAvisoAnulacion_(asunto, cuerpo)) return;
      if (!/rechaz|rchaz|\brc\b/.test(low)) return;
      const d = extraer_(asunto, cuerpo);
      if (cargado(d, m.getDate())) return;
      if (faltan.some(f => mismaIdentidad_(f.d, d) && dia(f.m.getDate()) === dia(m.getDate()))) return; // reenvío del mismo día
      faltan.push({ m, d, asunto, cuerpo });
    }));
    if (ths.length < 100) break;
  }
  faltan.sort((a, b) => a.m.getDate() - b.m.getDate());
  if (filtro) faltan.splice(0, faltan.length, ...faltan.filter(filtro)); // para recuperar solo los confirmados
  console.log('Rechazos en Gmail que no están en la hoja: ' + faltan.length);
  faltan.forEach(f => console.log(Utilities.formatDate(f.m.getDate(), tz, 'dd/MM/yyyy HH:mm') + ' · ' + (f.d.paciente || '(sin nombre)') + ' · ' + (f.d.dni || 's/DNI') + ' · ' + f.d.cat + ' · asunto: ' + f.asunto));
  if (escribir && faltan.length) {
    const log = [];
    faltan.forEach(f => {
      const dudoso = !f.d.paciente || f.d.cat === 'No especificado';
      agregar_(sh, f.m.getDate(), tz, { ...f.d, estado: dudoso ? 'A revisar' : 'Vigente', obs: 'Recuperado del mail (faltaba en la base). ' + (dudoso ? f.cuerpo.slice(0, 160) : ''), url: 'https://mail.google.com/mail/u/0/#all/' + f.m.getId() });
      log.push([f.m.getId(), Utilities.formatDate(f.m.getDate(), tz, "yyyy-MM-dd'T'HH:mm"), 'Recuperado', f.d.paciente || '']);
    });
    pr.getRange(pr.getLastRow() + 1, 1, log.length, 4).setValues(log);
    // Ordenar por fecha y hora y renumerar
    const n = sh.getLastRow() - 1;
    sh.getRange(2, 1, n, 15).sort([{ column: 2, ascending: true }, { column: 3, ascending: true }]);
    sh.getRange(2, 1, n, 1).setValues(Array.from({ length: n }, (_, i) => [i + 1]));
    console.log('Agregados y hoja ordenada: ' + faltan.length);
  }
  return faltan.length;
}

/* ================= Utilidades ================= */
function limpiarCuerpo_(s) {
  const corte = s.search(/\n\s*(El .{5,80} escribi[oó]:|On .{5,80} wrote:|-{2,}\s*Forwarded|De:\s.+\nEnviado)/i);
  if (corte > 0) s = s.slice(0, corte);
  return s.replace(/\n--\s*\n[\s\S]*$/, '').replace(/\n\s*--\s*$[\s\S]*/m, '').replace(/\n\s*Secretar[ií]a de guardia[\s\S]*$/i, '').replace(/^>.*$/gm, '').trim();
}
function apellidoAsunto_(asunto) {
  const partes = String(asunto || '').toUpperCase().replace(/^(RE|RV|FW|FWD):\s*/g, '').split(/[\/|-]/).map(x => x.trim()).filter(Boolean);
  const ruido = /^(LANARI|LANRI|LANARO|CABA|RC|RECHAZO|RECHAZOS|DERIVACION|DERIVACIÓN|AMBULANCIA|ANULACION|ANULACIÓN|ANULACION RECHAZO|CONFORMADO)$/;
  const cand = partes.filter(p => !ruido.test(p));
  let ap = cand.length ? cand[cand.length - 1] : '';
  // "ANULACION RECHAZO RAMOS", "ANULACION DEL RECHAZO DE RAMOS", "ANULACIÓN DE RC DEL PACIENTE RAMOS", "RECHAZO ANULADO RAMOS"…
  ap = ap.replace(/^(ANULACI[OÓ]N|ANULA(DO|R)?)\s+/, '').replace(/^(DE|DEL|EL)\s+/, '').replace(/^(RECHAZO|RC)(\s+ANULADO)?\s+/, '')
    .replace(/^(DE|DEL)\s+/, '').replace(/^(LA\s+|EL\s+)?PACIENTE\s+/, '').trim();
  return ap;
}
function sinAcentos_(s) { return String(s).normalize('NFD').replace(/[̀-ͯ]/g, ''); }
function titulo_(s) { return String(s || '').toLowerCase().replace(/(^|[\s,'-])([a-záéíóúüñ])/g, (a, b, c) => b + c.toUpperCase()).trim(); }
function capital_(s) { return s.charAt(0).toUpperCase() + s.slice(1); }

/** Prueba sin escribir nada: muestra cómo se interpretarían los últimos mails. */
function probar() {
  const tz = Session.getScriptTimeZone();
  GmailApp.search('from:' + RCFG.REMITENTE + ' rechazo newer_than:10d', 0, 10).forEach(th => th.getMessages().forEach(m => {
    if (m.getFrom().toLowerCase().indexOf(RCFG.REMITENTE) < 0) return;
    console.log(Utilities.formatDate(m.getDate(), tz, 'dd/MM HH:mm') + ' | ' + JSON.stringify(extraer_(m.getSubject(), limpiarCuerpo_(m.getPlainBody()))));
  }));
}

/** Pruebas de regresión sin acceso a Gmail/Sheets ni datos personales. */
function probarLogicaRechazos() {
  const assert = (fn, name) => { if (!fn()) throw new Error('Falló: ' + name); };
  const eq = (a, b) => JSON.stringify(a) === JSON.stringify(b);
  assert(() => esAnulacionEfectiva_('RE: RECHAZO / EJEMPLO', 'Anulado'), 'respuesta breve');
  assert(() => esAnulacionEfectiva_('Rechazo Anulado', 'Buenas noches se anula el rechazo de Ejemplo Nombre, el paciente se va de alta voluntaria'), 'aviso separado');
  assert(() => esAnulacionEfectiva_('Anulación de rechazo', 'Buen día se anula el rechazo de la paciente Ejemplo Nombre la misma quedará internada'), 'aviso sin nombre en asunto');
  assert(() => esAnulacionEfectiva_('RECHAZO / EJEMPLO', 'Se anula.'), 'anulación breve en hilo');
  assert(() => !esAnulacionEfectiva_('RECHAZO / EJEMPLO', 'No se anula el rechazo'), 'negación');
  assert(() => !esAnulacionEfectiva_('Pedido de anulación de rechazo', 'Solicito la anulación del rechazo'), 'pedido no ejecutado');
  assert(() => !esAvisoAnulacion_('Rechazo por cancelación de ambulancia', 'No se cuenta con ambulancia'), 'motivo no es aviso');
  assert(() => !esAvisoAnulacion_('RC / EJEMPLO', 'Se envía rechazo conformado de la paciente Ejemplo Nombre por falta de camas'), 'original');
  assert(() => datosAnulacion_('Anulación de rechazo', 'Se anula el rechazo de la paciente Ejemplo Nombre por ingreso').nombres.some(n => nombreComparable_(n) === 'ejemplo nombre'), 'extracción del nombre de anulación');
  assert(() => mismaIdentidad_({ paciente: 'Ejemplo Nombree', dni: '11111111' }, { paciente: 'Ejemplo Nombre', dni: '11.111.111' }), 'duplicado pese a error de nombre');
  assert(() => mismaIdentidad_({ ben: '1234567890/01' }, { ben: '123456789001' }), 'normalización del beneficio completo');
  assert(() => !mismaIdentidad_({ ben: '1234567890/01' }, { ben: '1234567890/02' }), 'no confundir integrantes del beneficio');
  assert(() => !mismaIdentidad_({ paciente: 'Ejemplo' }, { paciente: 'Ejemplo' }), 'no deduplicar por apellido aislado');
  assert(() => !mismaIdentidad_({ paciente: 'Ejemplo Nombre', dni: '11111111' }, { paciente: 'Ejemplo Nombre', dni: '22222222' }), 'DNI en conflicto');
  const f1 = { fila: 2, clave: '2026-12-01T20:00', paciente: 'Ejemplo Nombre', dni: '11111111', ben: '', tipo: 'original', mail: 'msg-a' };
  const f2 = { ...f1, fila: 3, clave: '2026-12-01T20:02', paciente: 'Ejemplo Nombree', mail: 'msg-b' };
  const f3 = { ...f1, fila: 4, clave: '2026-12-01T21:00', dni: '22222222', paciente: 'Ejemplo Otro', mail: 'msg-c' };
  const av = { ...f1, fila: 5, clave: '2026-12-02T01:00', tipo: 'aviso', mail: 'msg-d' };
  const f = [f1, f2, f3, av];
  assert(() => eq(seleccionarAnulacion_(f, { nombres: [] }, '2026-12-02T03:00', ['msg-a']), [2, 3]), 'hilo enlaza original y reenvío, no el aviso');
  assert(() => eq(seleccionarAnulacion_(f, { dni: '11111111', nombres: [] }, '2026-12-02T03:00', []), [2, 3]), 'ID enlaza ambas copias');
  assert(() => eq(seleccionarAnulacion_(f, { nombres: ['Ejemplo'] }, '2026-12-02T03:00', []), []), 'apellido ambiguo requiere revisión');
  assert(() => eq(seleccionarAnulacion_(f, { nombres: ['Ejemplo Nombre'] }, '2026-12-02T03:00', []), [2, 3]), 'nombre completo enlaza original y copia');
  assert(() => eq(seleccionarAnulacion_(f.concat([{ ...f1, fila: 6, clave: '2026-12-02T01:20', mail: 'msg-e' }]), { dni: '11111111', nombres: [] }, '2026-12-02T03:00', []), []), 'dos jornadas del mismo paciente requieren revisión sin hilo');
  assert(() => eq(seleccionarAnulacion_(f, { nombres: [] }, '2026-12-01T19:00', ['msg-a']), []), 'no anular rechazo posterior');
  console.log('20 pruebas de regresión de rechazos: OK (sin escritura)');
  return 'OK';
}
