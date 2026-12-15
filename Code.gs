/**
 * PORTAL JERÁRQUICO COORDINADORES & LITES - GOOGLE APPS SCRIPT
 * Base: 1XMEGNKelHFol-iQ6f8b5XA5wGr_yF6BS
 */

const SOURCE_SPREADSHEET_ID = '1XMEGNKelHFol-iQ6f8b5XA5wGr_yF6BS';
const APP_DB_SHEET_NAME = 'Gestion_LITES_App';
const LOG_SHEET_NAME = 'HistorialCambios';

// Índices exactos (Base 0: A=0 ... N=13 ... U=20, V=21, X=23, Z=25, AA=26, AB=27, AE=30)
const COL_IDX = {
  CC: 1,            // Columna B
  NOMBRE_1: 2,      // Columna C
  NOMBRE_2: 3,      // Columna D
  AREA: 13,         // Columna N
  LITE_NOMBRE: 20,  // Columna U
  ESCUELA: 21,      // Columna V
  COORD_NOMBRE: 23, // Columna X
  CORREO_DOC: 25,   // Columna Z
  LITE_CORREO: 26,  // Columna AA
  COORD_CORREO: 27, // Columna AB
  ESTADO_ACTIVO: 30 // Columna AE
};

function doGet() {
  initAppStorage();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Portal Académico LITES & Coordinación - CUN')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getMainDataSheet(ss) {
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const name = sheets[i].getName();
    if (name !== APP_DB_SHEET_NAME && name !== LOG_SHEET_NAME) {
      return sheets[i];
    }
  }
  throw new Error('No se encontró la pestaña de datos principal.');
}

function initAppStorage() {
  const ss = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
  
  if (!ss.getSheetByName(APP_DB_SHEET_NAME)) {
    const dbSheet = ss.insertSheet(APP_DB_SHEET_NAME);
    dbSheet.appendRow([
      'DocenteKey', 'LiteCorreo', 'LiteNombre', 'CC', 'NombreCompleto', 
      'CorreoDocente', 'Estado', 'Perfil', 'Observaciones', 'TareasJSON', 'Origen', 'UltimaModificacion'
    ]);
    dbSheet.getRange('A1:L1').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
  }
  
  if (!ss.getSheetByName(LOG_SHEET_NAME)) {
    const logSheet = ss.insertSheet(LOG_SHEET_NAME);
    logSheet.appendRow(['Fecha', 'Usuario', 'Accion', 'Objetivo']);
    logSheet.getRange('A1:D1').setFontWeight('bold');
  }
}

function esDocenteActivo(valorColAE) {
  const txt = String(valorColAE || '').toLowerCase().trim();
  if (!txt) return false;
  // Detecta "activo", "si", "true", "1", etc. (descarta "inactivo", "retirado", "no")
  if (txt.includes('inactivo') || txt.includes('retirado') || txt === 'no') return false;
  return txt.includes('activ') || txt === 'si' || txt === 'sí' || txt === '1' || txt === 'true';
}

function getAppData() {
  initAppStorage();
  const ss = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
  const loggedUserEmail = (Session.getActiveUser().getEmail() || '').toLowerCase().trim();

  // 1. Cargar registros guardados en Gestion_LITES_App (tanto de docentes como de LITEs gestionados por coordinador)
  const dbSheet = ss.getSheetByName(APP_DB_SHEET_NAME);
  const dbData = dbSheet.getDataRange().getValues();
  const appRecords = {};

  for (let i = 1; i < dbData.length; i++) {
    const key = String(dbData[i][0]).trim();
    if (!key) continue;
    let tareas = [];
    try {
      tareas = JSON.parse(dbData[i][9] || '[]');
    } catch (e) {
      tareas = [];
    }
    appRecords[key] = {
      key: key,
      liteCorreo: String(dbData[i][1]).toLowerCase().trim(),
      liteNombre: String(dbData[i][2]).trim(),
      cc: String(dbData[i][3]).trim(),
      nombre: String(dbData[i][4]).trim(),
      correo: String(dbData[i][5]).trim(),
      estado: String(dbData[i][6] || 'Listo'),
      perfil: String(dbData[i][7] || 'Estandar'),
      obs: String(dbData[i][8] || ''),
      tareas: tareas,
      origen: String(dbData[i][10] || 'BASE'),
      ultimaMod: String(dbData[i][11] || '')
    };
  }

  // 2. Leer la base principal
  const baseSheet = getMainDataSheet(ss);
  const baseData = baseSheet.getDataRange().getValues();

  let userRole = 'SIN_ASIGNACION'; // 'COORDINADOR' | 'LITE' | 'SIN_ASIGNACION'
  let userName = loggedUserEmail;
  let userEscuela = '';
  let userArea = '';

  const myDocentesMap = {};
  const litesBajoCargoMap = {}; // Si es coordinador, guarda sus LITEs y dentro los docentes de cada LITE

  for (let i = 1; i < baseData.length; i++) {
    const row = baseData[i];
    
    const colC = String(row[COL_IDX.NOMBRE_1] || '').trim();
    const colD = String(row[COL_IDX.NOMBRE_2] || '').trim();
    const nombreDocente = `${colC} ${colD}`.replace(/\s+/g, ' ').trim().toUpperCase();
    
    const area = String(row[COL_IDX.AREA] || '').trim();
    const liteNombre = String(row[COL_IDX.LITE_NOMBRE] || '').trim();
    const escuela = String(row[COL_IDX.ESCUELA] || '').trim();
    const coordNombre = String(row[COL_IDX.COORD_NOMBRE] || '').trim();
    const correoDoc = String(row[COL_IDX.CORREO_DOC] || '').toLowerCase().trim();
    const liteCorreo = String(row[COL_IDX.LITE_CORREO] || '').toLowerCase().trim();
    const coordCorreo = String(row[COL_IDX.COORD_CORREO] || '').toLowerCase().trim();
    const ccRaw = String(row[COL_IDX.CC] || '').trim();
    const rawColAE = String(row[COL_IDX.ESTADO_ACTIVO] || '').trim();
    const activo = esDocenteActivo(rawColAE);

    if (!nombreDocente) continue;

    // A) Verificar si el usuario logueado es el COORDINADOR (Columna AB)
    if (loggedUserEmail && coordCorreo === loggedUserEmail) {
      userRole = 'COORDINADOR';
      if (coordNombre) userName = coordNombre;
      if (!userEscuela && escuela) userEscuela = escuela;
      // Nota: Los coordinadores NO tienen área, solo escuela

      if (liteCorreo && liteCorreo.includes('@')) {
        if (!litesBajoCargoMap[liteCorreo]) {
          const liteKey = `LITE_CARD_${liteCorreo}`;
          const savedLite = appRecords[liteKey];
          litesBajoCargoMap[liteCorreo] = {
            id: liteKey,
            liteCorreo: liteCorreo,
            nombre: liteNombre || liteCorreo,
            correo: liteCorreo,
            area: area,
            escuela: escuela,
            estado: savedLite ? savedLite.estado : 'Activo',
            perfil: savedLite ? savedLite.perfil : 'Estandar',
            obs: savedLite ? savedLite.obs : '',
            tareas: savedLite ? savedLite.tareas : [],
            ultimaMod: savedLite ? savedLite.ultimaMod : 'Cargado desde Base Principal',
            docentesMap: {}
          };
        } else {
          if (!litesBajoCargoMap[liteCorreo].area && area) litesBajoCargoMap[liteCorreo].area = area;
          if (!litesBajoCargoMap[liteCorreo].escuela && escuela) litesBajoCargoMap[liteCorreo].escuela = escuela;
        }

        // Registrar cada docente perteneciente a ese LITE para el drill-down del coordinador
        const docKey = `BASE_${liteCorreo}_${nombreDocente}`;
        const savedDoc = appRecords[docKey];
        if (!savedDoc || savedDoc.origen !== 'RETIRADO') {
          litesBajoCargoMap[liteCorreo].docentesMap[docKey] = {
            id: docKey,
            cc: (savedDoc && savedDoc.cc) ? savedDoc.cc : ccRaw,
            nombre: nombreDocente,
            correo: (savedDoc && savedDoc.correo && savedDoc.correo.includes('@')) ? savedDoc.correo : correoDoc,
            activo: activo,
            estadoColAE: rawColAE || (activo ? 'Activo' : 'Inactivo'),
            estado: savedDoc ? savedDoc.estado : 'Listo',
            perfil: savedDoc ? savedDoc.perfil : 'Estandar',
            obs: savedDoc ? savedDoc.obs : '',
            tareas: savedDoc ? savedDoc.tareas : [{ texto: 'Libro Calificador', estado: 'No', fecha: '' }],
            origen: 'BASE'
          };
        }
      }
    }

    // B) Verificar si el usuario logueado es el LITE (Columna AA)
    if (loggedUserEmail && liteCorreo === loggedUserEmail) {
      if (userRole !== 'COORDINADOR') userRole = 'LITE';
      if (liteNombre) userName = liteNombre;
      if (!userEscuela && escuela) userEscuela = escuela;
      if (!userArea && area) userArea = area;

      const docKey = `BASE_${liteCorreo}_${nombreDocente}`;
      const saved = appRecords[docKey];
      if (saved && saved.origen === 'RETIRADO') continue;

      myDocentesMap[docKey] = {
        id: docKey,
        liteCorreo: liteCorreo,
        liteNombre: liteNombre,
        cc: (saved && saved.cc) ? saved.cc : ccRaw,
        nombre: nombreDocente,
        correo: (saved && saved.correo && saved.correo.includes('@')) ? saved.correo : correoDoc,
        activo: activo,
        estadoColAE: rawColAE || (activo ? 'Activo' : 'Inactivo'),
        estado: saved ? saved.estado : 'Listo',
        perfil: saved ? saved.perfil : 'Estandar',
        obs: saved ? saved.obs : '',
        tareas: saved ? saved.tareas : [{ texto: 'Libro Calificador', estado: 'No', fecha: '' }],
        origen: 'BASE',
        ultimaMod: saved ? saved.ultimaMod : 'Cargado desde Base Principal'
      };
    }
  }

  // Agregar docentes manuales creados en la app
  Object.values(appRecords).forEach(rec => {
    if (rec.origen === 'MANUAL') {
      if (rec.liteCorreo === loggedUserEmail) {
        if (userRole === 'SIN_ASIGNACION') userRole = 'LITE';
        myDocentesMap[rec.key] = {
          id: rec.key,
          liteCorreo: rec.liteCorreo,
          liteNombre: rec.liteNombre,
          cc: rec.cc,
          nombre: rec.nombre,
          correo: rec.correo,
          activo: true,
          estadoColAE: 'Activo (Manual)',
          estado: rec.estado,
          perfil: rec.perfil,
          obs: rec.obs,
          tareas: rec.tareas,
          origen: 'MANUAL',
          ultimaMod: rec.ultimaMod
        };
      }
      if (litesBajoCargoMap[rec.liteCorreo]) {
        litesBajoCargoMap[rec.liteCorreo].docentesMap[rec.key] = {
          id: rec.key,
          cc: rec.cc,
          nombre: rec.nombre,
          correo: rec.correo,
          activo: true,
          estadoColAE: 'Activo (Manual)',
          estado: rec.estado,
          perfil: rec.perfil,
          obs: rec.obs,
          tareas: rec.tareas,
          origen: 'MANUAL'
        };
      }
    }
  });

  // Convertir mapas de LITEs a array limpio para el coordinador
  const litesList = Object.values(litesBajoCargoMap).map(l => {
    const docsArr = Object.values(l.docentesMap);
    delete l.docentesMap;
    l.docentes = docsArr;
    return l;
  }).sort((a, b) => a.nombre.localeCompare(b.nombre));

  return {
    loggedUser: loggedUserEmail,
    role: userRole,
    userName: userName,
    escuela: userEscuela,
    area: userRole === 'COORDINADOR' ? '' : userArea,
    docentes: Object.values(myDocentesMap),
    lites: litesList
  };
}

function formatearFechaBonita(fechaISO) {
  if (!fechaISO) return 'sin fecha definida';
  const partes = fechaISO.split('-');
  if (partes.length !== 3) return fechaISO;
  return `${partes[2]}/${partes[1]}/${partes[0]}`;
}

function enviarNotificacionAsignacion(destinatario, tarea, remitenteEmail, remitenteName, esParaLite) {
  const fechaLegible = formatearFechaBonita(tarea.fecha);
  const nombreDest = destinatario.nombre;
  const nombreRemitente = remitenteName || remitenteEmail;
  const nombreTarea = tarea.texto;
  const rolDestino = esParaLite ? 'LITE' : 'facilitador';

  if (destinatario.correo && destinatario.correo.includes('@')) {
    const asunto = `Nueva tarea asignada: ${nombreTarea} (Fecha: ${fechaLegible})`;
    const cuerpo = 
      `Hola ${rolDestino} ${nombreDest},\n\n` +
      `No se te olvide que tienes la tarea "${nombreTarea}" para la fecha ${fechaLegible}!\n\n` +
      `Cordialmente,\n` +
      `${nombreRemitente} - Gestión Académica CUN`;
    MailApp.sendEmail(destinatario.correo, asunto, cuerpo);
  }

  if (remitenteEmail && remitenteEmail.includes('@')) {
    const asuntoRem = `Asignaste tarea a ${nombreDest}: ${nombreTarea}`;
    const cuerpoRem = 
      `Hola ${nombreRemitente},\n\n` +
      `Recuerda que le asignaste la tarea "${nombreTarea}" al ${rolDestino} ${nombreDest} para la fecha ${fechaLegible}.\n\n` +
      `El sistema les enviará a ambos un recordatorio automático un día antes del vencimiento.`;
    MailApp.sendEmail(remitenteEmail, asuntoRem, cuerpoRem);
  }
}

/**
 * Guarda ficha/tareas tanto de un Facilitador (por un LITE) como de un LITE (por un Coordinador)
 */
function saveRegistro(registro, remitenteEmail, remitenteName) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
    const dbSheet = ss.getSheetByName(APP_DB_SHEET_NAME);
    const data = dbSheet.getDataRange().getValues();
    
    const loggedUser = Session.getActiveUser().getEmail() || remitenteEmail;
    const stamp = `${loggedUser} (${Utilities.formatDate(new Date(), 'America/Bogota', 'dd/MM HH:mm')})`;
    
    const isLiteCard = registro.origen === 'LITE_CARD';
    const isNewManual = !registro.id;
    const recordKey = registro.id || `MANUAL_${loggedUser}_${new Date().getTime()}`;
    const origen = isLiteCard ? 'LITE_CARD' : (isNewManual ? 'MANUAL' : (registro.origen || 'BASE'));
    const targetLite = isLiteCard ? registro.correo.toLowerCase().trim() : (registro.liteCorreo || loggedUser).toLowerCase().trim();

    const tareasProcesadas = (registro.tareas || []).map(t => {
      if (t.enviarAlertaAhora && t.fecha) {
        enviarNotificacionAsignacion(registro, t, loggedUser, remitenteName, isLiteCard);
        t.notificadoAsignacion = true;
        delete t.enviarAlertaAhora;
      }
      return t;
    });

    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === recordKey) {
        rowIndex = i + 1;
        break;
      }
    }

    const rowValues = [
      recordKey,
      targetLite,
      registro.liteNombre || (isLiteCard ? registro.nombre : remitenteName) || '',
      registro.cc || '',
      registro.nombre.toUpperCase().trim(),
      (registro.correo || '').toLowerCase().trim(),
      registro.estado || 'Listo',
      registro.perfil || 'Estandar',
      registro.obs || '',
      JSON.stringify(tareasProcesadas),
      origen,
      stamp
    ];

    if (rowIndex > 0) {
      dbSheet.getRange(rowIndex, 1, 1, 12).setValues([rowValues]);
      logAction(ss, loggedUser, `Actualizó ${isLiteCard ? 'LITE' : 'Docente'}`, registro.nombre);
    } else {
      dbSheet.appendRow(rowValues);
      logAction(ss, loggedUser, isNewManual ? 'Agregó docente manual' : `Registró seguimiento ${isLiteCard ? 'LITE' : 'Docente'}`, registro.nombre);
    }

    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function deleteDocente(docente) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
    const dbSheet = ss.getSheetByName(APP_DB_SHEET_NAME);
    const data = dbSheet.getDataRange().getValues();
    const loggedUser = Session.getActiveUser().getEmail() || '';
    const stamp = `Retirado por ${loggedUser} (${Utilities.formatDate(new Date(), 'America/Bogota', 'dd/MM HH:mm')})`;

    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === docente.id) {
        rowIndex = i + 1;
        break;
      }
    }

    if (docente.origen === 'MANUAL' && rowIndex > 0) {
      dbSheet.deleteRow(rowIndex);
    } else {
      const rowValues = [
        docente.id, docente.liteCorreo || loggedUser, docente.liteNombre || '', docente.cc || '',
        docente.nombre, docente.correo || '', docente.estado, docente.perfil,
        docente.obs || '', JSON.stringify(docente.tareas || []), 'RETIRADO', stamp
      ];
      if (rowIndex > 0) {
        dbSheet.getRange(rowIndex, 1, 1, 12).setValues([rowValues]);
      } else {
        dbSheet.appendRow(rowValues);
      }
    }

    logAction(ss, loggedUser, 'Retiró docente de vista', docente.nombre);
    return getAppData();
  } finally {
    lock.releaseLock();
  }
}

function logAction(ss, user, accion, objetivo) {
  const logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (logSheet) {
    logSheet.appendRow([new Date(), user, accion, objetivo]);
  }
}

function enviarRecordatoriosUnDiaAntes() {
  const ss = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
  const dbSheet = ss.getSheetByName(APP_DB_SHEET_NAME);
  if (!dbSheet) return;

  const data = dbSheet.getDataRange().getValues();
  const manana = new Date();
  manana.setDate(manana.getDate() + 1);
  const mananaStr = Utilities.formatDate(manana, 'America/Bogota', 'yyyy-MM-dd');

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (String(row[10] || '') === 'RETIRADO') continue;

    const liteCorreo = String(row[1] || '').trim();
    const liteNombre = String(row[2] || liteCorreo).trim();
    const nombreDest = String(row[4] || '').trim();
    const correoDest = String(row[5] || '').trim();
    const esLite = String(row[10] || '') === 'LITE_CARD';
    const rolLabel = esLite ? 'LITE' : 'facilitador';
    
    let tareas = [];
    try {
      tareas = JSON.parse(row[9] || '[]');
    } catch (e) {
      continue;
    }

    let huboCambios = false;

    tareas.forEach(t => {
      const siguePendiente = !['Si', 'No aplica', 'Renuncio'].includes(t.estado);
      if (t.fecha === mananaStr && siguePendiente && !t.recordatorio1DiaEnviado) {
        const fechaLegible = formatearFechaBonita(t.fecha);

        if (correoDest && correoDest.includes('@')) {
          MailApp.sendEmail(
            correoDest,
            `Recordatorio mañana: ${t.texto}`,
            `Hola ${rolLabel} ${nombreDest},\n\nEste es un recordatorio de que mañana (${fechaLegible}) vence la tarea "${t.texto}".\n\nSi ya hiciste esta tarea, ignora este mensaje.`
          );
        }

        if (!esLite && liteCorreo && liteCorreo.includes('@')) {
          MailApp.sendEmail(
            liteCorreo,
            `Recordatorio LITE mañana: ${t.texto} - ${nombreDest}`,
            `Hola ${liteNombre},\n\nRecuerda que mañana (${fechaLegible}) se cumple el plazo de la tarea "${t.texto}" que le asignaste al facilitador ${nombreDest}.\n\nSi ya hiciste esta tarea, ignora este mensaje.`
          );
        }

        t.recordatorio1DiaEnviado = true;
        huboCambios = true;
      }
    });

    if (huboCambios) {
      dbSheet.getRange(i + 1, 10).setValue(JSON.stringify(tareas));
    }
  }
}

function instalarRelojRecordatorios() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'enviarRecordatoriosUnDiaAntes') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('enviarRecordatoriosUnDiaAntes')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();
}