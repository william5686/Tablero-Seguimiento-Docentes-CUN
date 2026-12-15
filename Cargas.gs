const CARGAS_SPREADSHEET_ID = '1APp4eYG74XaObL8A0hdAr9bWtaotvIE36q16HFy0Q3s';
const GID_PLAN_CARGAS = 1619001755;
const HOJA_FUNCIONES_SUSTANTIVAS = 'Funciones_Sustantivas';

function normalizarTxt(txt) {
  return String(txt || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toLowerCase();
}

function redondear2(num) {
  return Math.round((Number(num) || 0) * 100) / 100;
}

/**
 * Obtiene o crea la pestaña "Funciones_Sustantivas" dentro de la hoja principal de gestión.
 */
function obtenerHojaFuncionesSustantivas() {
  const ss = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
  let hoja = ss.getSheetByName(HOJA_FUNCIONES_SUSTANTIVAS);
  if (!hoja) {
    hoja = ss.insertSheet(HOJA_FUNCIONES_SUSTANTIVAS);
    const encabezados = [
      'ID_Funcion',
      'Docente_ID',
      'Docente_CC',
      'Docente_Correo',
      'Docente_Nombre',
      'LITE_Correo',
      'Nombre_Funcion',
      'Horas_Semanales',
      'Fecha_Inicio',
      'Fecha_Fin',
      'Ultima_Modificacion'
    ];
    hoja.getRange(1, 1, 1, encabezados.length)
      .setValues([encabezados])
      .setFontWeight('bold')
      .setBackground('#0f172a')
      .setFontColor('#ffffff');
    hoja.setFrozenRows(1);
  }
  return hoja;
}

/**
 * Devuelve todas las funciones sustantivas indexadas por ID, Correo y Cédula del docente.
 */
function obtenerMapaFuncionesSustantivas() {
  const hoja = obtenerHojaFuncionesSustantivas();
  const mapa = { porId: {}, porCorreo: {}, porCC: {} };

  if (hoja.getLastRow() < 2) return mapa;

  const datos = hoja.getDataRange().getDisplayValues();
  for (let i = 1; i < datos.length; i++) {
    const f = datos[i];
    const nombreFuncion = String(f[6] || '').trim();
    if (!nombreFuncion) continue;

    const item = {
      idFuncion:   String(f[0] || '').trim(),
      docenteId:   String(f[1] || '').trim(),
      cc:          String(f[2] || '').trim(),
      correo:      String(f[3] || '').trim().toLowerCase(),
      nombreDoc:   String(f[4] || '').trim(),
      liteCorreo:  String(f[5] || '').trim().toLowerCase(),
      nombre:      nombreFuncion,
      horas:       parseFloat(String(f[7] || '0').replace(',', '.')) || 0,
      fechaInicio: String(f[8] || '').trim(),
      fechaFin:    String(f[9] || '').trim(),
      ultimaMod:   String(f[10] || '').trim()
    };

    if (item.docenteId) {
      if (!mapa.porId[item.docenteId]) mapa.porId[item.docenteId] = [];
      mapa.porId[item.docenteId].push(item);
    }
    if (item.correo) {
      if (!mapa.porCorreo[item.correo]) mapa.porCorreo[item.correo] = [];
      mapa.porCorreo[item.correo].push(item);
    }
    if (item.cc) {
      if (!mapa.porCC[item.cc]) mapa.porCC[item.cc] = [];
      mapa.porCC[item.cc].push(item);
    }
  }

  return mapa;
}

/**
 * Guarda, actualiza o elimina las funciones sustantivas de un docente específico.
 */
function guardarFuncionesSustantivasDocente(docenteInfo, listaFunciones, editorCorreo, editorNombre) {
 /**
 * Convierte fecha YYYY-MM-DD a DD/MM/YYYY para los correos.
 */
function formatearFechaCorreoFS(fechaISO) {
  const txt = String(fechaISO || '').trim();
  const p = txt.split('-');
  return p.length === 3 ? `${p[2]}/${p[1]}/${p[0]}` : txt;
}

/**
 * Guarda, actualiza o elimina las funciones sustantivas de un docente específico
 * y envía notificación por correo al docente y confirmación al LITE cuando hay cambios.
 */
function guardarFuncionesSustantivasDocente(docenteInfo, listaFunciones, editorCorreo, editorNombre, enviarNotificacion) {
  const hoja = obtenerHojaFuncionesSustantivas();
  const docIdNorm = String(docenteInfo.id || '').trim();
  const docCorreoNorm = String(docenteInfo.correo || '').trim().toLowerCase();
  const docCCNorm = String(docenteInfo.cc || '').trim();
  const editorCorreoNorm = String(editorCorreo || '').trim().toLowerCase();
  const debeNotificar = enviarNotificacion !== false;

  // 1. Capturar funciones anteriores antes de reemplazar para detectar cambios reales
  const anteriores = [];
  if (hoja.getLastRow() >= 2) {
    const datos = hoja.getDataRange().getDisplayValues();
    for (let r = datos.length - 1; r >= 1; r--) {
      const rowId = String(datos[r][1] || '').trim();
      const rowCorreo = String(datos[r][3] || '').trim().toLowerCase();
      const rowCC = String(datos[r][2] || '').trim();

      const coincideId = docIdNorm && rowId === docIdNorm;
      const coincideCorreo = docCorreoNorm && rowCorreo === docCorreoNorm;
      const coincideCC = docCCNorm && rowCC === docCCNorm;

      if (coincideId || coincideCorreo || coincideCC) {
        anteriores.push({
          nombre:      String(datos[r][6] || '').trim(),
          horas:       parseFloat(String(datos[r][7] || '0').replace(',', '.')) || 0,
          fechaInicio: String(datos[r][8] || '').trim(),
          fechaFin:    String(datos[r][9] || '').trim()
        });
        hoja.deleteRow(r + 1);
      }
    }
  }

  const limpias = (listaFunciones || [])
    .filter(fn => String(fn.nombre || '').trim() !== '')
    .map(fn => ({
      idFuncion:   fn.idFuncion || '',
      nombre:      String(fn.nombre || '').trim(),
      horas:       parseFloat(String(fn.horas || '0').replace(',', '.')) || 0,
      fechaInicio: String(fn.fechaInicio || '').trim(),
      fechaFin:    String(fn.fechaFin || '').trim()
    }));

  const ahoraStr = Utilities.formatDate(new Date(), 'America/Bogota', 'dd/MM/yyyy HH:mm');
  const marcaEditor = `${ahoraStr} (${editorNombre || editorCorreo || 'LITE'})`;

  // 2. Guardar filas actualizadas
  if (limpias.length > 0) {
    const nuevasFilas = limpias.map((fn, idx) => [
      fn.idFuncion || `FS_${new Date().getTime()}_${idx}`,
      docIdNorm,
      docCCNorm,
      docCorreoNorm,
      String(docenteInfo.nombre || '').trim(),
      String(docenteInfo.liteCorreo || editorCorreo || '').trim().toLowerCase(),
      fn.nombre,
      fn.horas,
      fn.fechaInicio,
      fn.fechaFin,
      marcaEditor
    ]);

    const filaInicio = hoja.getLastRow() + 1;
    const rango = hoja.getRange(filaInicio, 1, nuevasFilas.length, 11);
    rango.setNumberFormat('@');
    rango.setValues(nuevasFilas);
  }

  // 3. Comparar si hubo cambios reales en funciones sustantivas
  const firmaLista = (arr) => (arr || [])
    .map(f => `${normalizarTxt(f.nombre)}|${redondear2(f.horas)}|${f.fechaInicio}|${f.fechaFin}`)
    .sort()
    .join(';;');

  const huboCambios = firmaLista(anteriores) !== firmaLista(limpias);

  // 4. Enviar correos al docente y confirmación al LITE
  if (debeNotificar && huboCambios) {
    const formatearLinea = (fn) => {
      const fIni = formatearFechaCorreoFS(fn.fechaInicio);
      const fFin = formatearFechaCorreoFS(fn.fechaFin);
      const vigencia = (fIni || fFin)
        ? ` | Vigencia: ${fIni || 'Sin inicio'} a ${fFin || 'Sin fecha fin'}`
        : '';
      return `• ${fn.nombre}: +${redondear2(fn.horas)} horas/semana${vigencia}`;
    };

    const totalHorasFS = redondear2(limpias.reduce((acc, f) => acc + f.horas, 0));
    const detalleActual = limpias.map(formatearLinea).join('\n');
    const detalleAnteriores = anteriores.map(formatearLinea).join('\n');
    const nombresResumen = limpias.map(f => f.nombre).join(', ');
    const remitenteNombre = editorNombre || editorCorreoNorm || 'Tu LITE';

    // Correo al Docente
    if (docCorreoNorm && docCorreoNorm.includes('@')) {
      if (limpias.length > 0) {
        const asuntoDoc = `Función Sustantiva asignada: ${nombresResumen}`;
        const cuerpoDoc =
          `Hola ${docenteInfo.nombre},\n\n` +
          `${remitenteNombre} te ha asignado o actualizado las siguientes funciones sustantivas, las cuales se suman a tus horas semanales:\n\n` +
          `${detalleActual}\n\n` +
          `Total horas semanales por funciones sustantivas: +${totalHorasFS} h/semana.\n\n` +
          `Cualquier inquietud puedes responder a ${editorCorreoNorm || 'tu LITE'}.`;

        MailApp.sendEmail(docCorreoNorm, asuntoDoc, cuerpoDoc);
      } else {
        const asuntoDoc = `Actualización de Función Sustantiva`;
        const cuerpoDoc =
          `Hola ${docenteInfo.nombre},\n\n` +
          `${remitenteNombre} ha retirado las siguientes funciones sustantivas de tu carga semanal:\n\n` +
          `${detalleAnteriores}\n\n` +
          `Actualmente tienes 0 horas semanales por funciones sustantivas.`;

        MailApp.sendEmail(docCorreoNorm, asuntoDoc, cuerpoDoc);
      }
    }

    // Correo de confirmación al LITE (editor)
    if (editorCorreoNorm && editorCorreoNorm.includes('@')) {
      const asuntoLite = limpias.length > 0
        ? `Confirmación: Asignaste función sustantiva a ${docenteInfo.nombre}`
        : `Confirmación: Retiraste función sustantiva a ${docenteInfo.nombre}`;

      const cuerpoLite =
        `Hola ${remitenteNombre},\n\n` +
        `Se guardaron los cambios en las funciones sustantivas de ${docenteInfo.nombre}${docCorreoNorm ? ' (' + docCorreoNorm + ')' : ''}.\n\n` +
        (limpias.length > 0
          ? `Funciones sustantivas vigentes (+${totalHorasFS} h/semana en total):\n${detalleActual}\n\n`
          : `Funciones sustantivas retiradas:\n${detalleAnteriores}\n\nEl docente queda con 0 horas por funciones sustantivas.\n\n`) +
        (docCorreoNorm && docCorreoNorm.includes('@')
          ? `También se envió la notificación automática al correo del docente (${docCorreoNorm}).`
          : `Nota: Este docente no tiene correo registrado en su ficha, por lo que no se le pudo enviar notificación.`);

      MailApp.sendEmail(editorCorreoNorm, asuntoLite, cuerpoLite);
    }
  }

  // 5. Registrar en HistorialCambios si existe
  if (huboCambios) {
    try {
      const ss = SpreadsheetApp.openById(SOURCE_SPREADSHEET_ID);
      const logSheet = ss.getSheetByName(typeof LOG_SHEET_NAME !== 'undefined' ? LOG_SHEET_NAME : 'HistorialCambios');
      if (logSheet) {
        const resumenFn = limpias.length > 0
          ? limpias.map(f => `${f.nombre} (${f.horas}h)`).join(', ')
          : 'Sin funciones sustantivas';
        logSheet.appendRow([
          ahoraStr,
          editorCorreo || '',
          editorNombre || '',
          docenteInfo.nombre || '',
          'Funciones Sustantivas',
          resumenFn
        ]);
      }
    } catch (e) {}
  }

  return obtenerMapaFuncionesSustantivas();
}
}

/**
 * Busca las funciones sustantivas de un docente por correo o cédula (sin duplicar si coincide por ambos).
 */
function obtenerFuncionesSustantivasDeDocente(correoNorm, ccNorm) {
  const mapa = obtenerMapaFuncionesSustantivas();
  const vistas = new Set();
  const lista = [];

  const agregarSinDuplicar = (arr) => {
    (arr || []).forEach(item => {
      const llave = item.idFuncion || `${item.nombre}_${item.horas}_${item.fechaInicio}_${item.fechaFin}`;
      if (!vistas.has(llave)) {
        vistas.add(llave);
        lista.push(item);
      }
    });
  };

  if (correoNorm && mapa.porCorreo[correoNorm]) agregarSinDuplicar(mapa.porCorreo[correoNorm]);
  if (ccNorm && mapa.porCC[ccNorm]) agregarSinDuplicar(mapa.porCC[ccNorm]);

  return lista;
}

function obtenerHojaDeCarga(ss) {
  const hojas = ss.getSheets();
  const porGid = hojas.find(h => h.getSheetId() === GID_PLAN_CARGAS);
  if (porGid && esHojaDeCargaValida(porGid)) return porGid;

  for (let h of hojas) {
    if (esHojaDeCargaValida(h)) return h;
  }

  return porGid ||
         hojas.find(h => normalizarTxt(h.getName()).includes('carga')) ||
         hojas.find(h => normalizarTxt(h.getName()).includes('plan'));
}

function esHojaDeCargaValida(hoja) {
  if (hoja.getLastRow() < 1 || hoja.getLastColumn() < 20) return false;
  const encabezados = hoja.getRange(1, 1, 1, Math.min(25, hoja.getLastColumn())).getDisplayValues()[0].map(normalizarTxt);
  const colA = encabezados[0] || '';
  const colG = encabezados[6] || '';
  const colT = encabezados[19] || '';

  const tieneMateriaEnG = colG.includes('materia') || colG.includes('asignatura') || colG.includes('curso');
  const tienePeriodoEnA = colA.includes('periodo');
  const tieneCorreoEnT  = colT.includes('correo') || colT.includes('mail');

  return tieneMateriaEnG && (tienePeriodoEnA || tieneCorreoEnT);
}

/**
 * Busca en "Base Principal" por CORREO DOCENTE (Columna Z)
 * y obtiene Modalidad (Columna L) y Descripción Clase Nómina (Columna Q).
 */
function obtenerInfoBasePrincipal(ss, correoNorm) {
  const info = {
    modalidadDocente: '',
    claseNomina: '',
    esMedioTiempo: false,
    limiteHoras: 42
  };

  if (!correoNorm) return info;

  const hojas = ss.getSheets();
  const hojaBase = hojas.find(h => normalizarTxt(h.getName()) === 'base principal') ||
                   hojas.find(h => normalizarTxt(h.getName()).includes('base principal'));

  if (!hojaBase || hojaBase.getLastRow() < 2) return info;

  const datosBase = hojaBase.getDataRange().getDisplayValues();

  for (let i = 1; i < datosBase.length; i++) {
    const fila = datosBase[i];
    const correoZ = String(fila[25] || '').trim().toLowerCase();
    if (correoZ !== correoNorm) continue;

    const modL = String(fila[11] || '').trim();
    const nominaQ = String(fila[16] || '').trim();

    if (modL && !info.modalidadDocente) info.modalidadDocente = modL;
    if (nominaQ && !info.claseNomina) info.claseNomina = nominaQ;

    if (info.modalidadDocente && info.claseNomina) break;
  }

  info.esMedioTiempo = normalizarTxt(info.claseNomina).includes('medio tiempo');
  info.limiteHoras = info.esMedioTiempo ? 21 : 42;

  return info;
}

/**
 * Consulta la carga académica completa incluyendo Funciones Sustantivas.
 */
function obtenerCargaPorCorreo(correoBuscado, ccBuscada) {
  const correoNorm = String(correoBuscado || '').trim().toLowerCase();
  const ccNorm = String(ccBuscada || '').trim();
  const ssCargas = SpreadsheetApp.openById(CARGAS_SPREADSHEET_ID);
  const infoBase = obtenerInfoBasePrincipal(ssCargas, correoNorm);
  const funcionesSust = obtenerFuncionesSustantivasDeDocente(correoNorm, ccNorm);
  const horasFuncionesSust = redondear2(
    funcionesSust.reduce((acc, fn) => acc + (Number(fn.horas) || 0), 0)
  );

  const vacio = {
    identificacion: ccNorm,
    dependencia: '',
    divisorVirtual: 50,
    esEmprendimiento: false,
    motivoPreparacion: infoBase.esMedioTiempo ? 'Medio Tiempo' : 'Tiempo Completo',
    modalidadDocente: infoBase.modalidadDocente,
    claseNomina: infoBase.claseNomina,
    esMedioTiempo: infoBase.esMedioTiempo,
    totalGrupos: 0,
    gruposPresenciales: 0,
    gruposVirtuales: 0,
    totalCreditosPresenciales: 0,
    horasPresenciales: 0,
    estudiantesVirtuales2Cred: 0,
    estudiantesVirtuales3Cred: 0,
    totalInscritosVirtuales: 0,
    horasVirtuales2Cred: 0,
    horasVirtuales3Cred: 0,
    horasVirtualesOtrosCred: 0,
    totalHorasVirtuales: 0,
    horasPreparacion: 0,
    horasTutoria: 0,
    funcionesSustantivas: funcionesSust,
    horasFuncionesSustantivas: horasFuncionesSust,
    totalHoras: horasFuncionesSust,
    limiteHoras: infoBase.limiteHoras,
    horasDisponibles: redondear2(infoBase.limiteHoras - horasFuncionesSust),
    tieneHorasDisponibles: (infoBase.limiteHoras - horasFuncionesSust) >= 0,
    textoHorasDisponibles: (infoBase.limiteHoras - horasFuncionesSust) < 0
      ? 'No tiene horas disponibles'
      : `${redondear2(infoBase.limiteHoras - horasFuncionesSust)} h`,
    sobrecargado: horasFuncionesSust > infoBase.limiteHoras,
    estadoCarga: horasFuncionesSust > infoBase.limiteHoras ? 'Sobrecargado' : 'Estable',
    asignaturas: []
  };

  if (!correoNorm) return vacio;

  const hojaCargas = obtenerHojaDeCarga(ssCargas);
  if (!hojaCargas) {
    const nombres = ssCargas.getSheets().map(h => `${h.getName()} (gid=${h.getSheetId()})`).join(', ');
    throw new Error('No se encontró la pestaña de Carga Académica. Pestañas disponibles: ' + nombres);
  }

  const datos = hojaCargas.getDataRange().getDisplayValues();
  const resultado = JSON.parse(JSON.stringify(vacio));
  const divisoresUsados = new Set();

  for (let i = 1; i < datos.length; i++) {
    const fila = datos[i];

    const correoFila = String(fila[19] || '').trim().toLowerCase();
    if (correoFila !== correoNorm) continue;

    const dia = String(fila[26] || '').trim();
    const esPresencial = dia !== '';

    const creditos  = parseFloat(String(fila[7] || '0').replace(',', '.')) || 0;
    const inscritos = parseInt(String(fila[13] || '0').replace(/\D/g, ''), 10) || 0;
    const capacidad = parseInt(String(fila[12] || '0').replace(/\D/g, ''), 10) || 0;
    const dependenciaFila = String(fila[40] || '').trim();

    if (!resultado.identificacion) resultado.identificacion = String(fila[17] || '').trim();
    if (!resultado.dependencia && dependenciaFila) resultado.dependencia = dependenciaFila;

    const esEmprendimiento = normalizarTxt(dependenciaFila || resultado.dependencia).includes('emprendimiento');
    const divisorFila = esEmprendimiento ? 40 : 50;

    resultado.totalGrupos += 1;
    let horasAsignatura = 0;

    if (esPresencial) {
      resultado.gruposPresenciales += 1;
      resultado.totalCreditosPresenciales += creditos;
      horasAsignatura = creditos;
    } else {
      resultado.gruposVirtuales += 1;
      resultado.totalInscritosVirtuales += inscritos;
      horasAsignatura = (creditos * inscritos) / divisorFila;
      divisoresUsados.add(divisorFila);

      if (creditos === 2) {
        resultado.estudiantesVirtuales2Cred += inscritos;
        resultado.horasVirtuales2Cred += horasAsignatura;
      } else if (creditos === 3) {
        resultado.estudiantesVirtuales3Cred += inscritos;
        resultado.horasVirtuales3Cred += horasAsignatura;
      } else {
        resultado.horasVirtualesOtrosCred += horasAsignatura;
      }
    }

    resultado.asignaturas.push({
      periodo:      String(fila[0] || '').trim(),
      codigo:       String(fila[5] || '').trim(),
      materia:      String(fila[6] || '').trim(),
      modalidad:    esPresencial ? 'Presencial' : 'Virtual',
      dia:          dia,
      esPresencial: esPresencial,
      creditos:     creditos,
      horas:        redondear2(horasAsignatura),
      idGrupo:      String(fila[9] || '').trim(),
      grupo:        String(fila[10] || '').trim(),
      inscritos:    inscritos,
      capacidad:    capacidad,
      sede:         String(fila[23] || '').trim(),
      modulo:       String(fila[33] || '').trim(),
      jornada:      String(fila[39] || '').trim(),
      dependencia:  dependenciaFila,
      divisor:      divisorFila
    });
  }

  if (divisoresUsados.size === 1) {
    resultado.divisorVirtual = Array.from(divisoresUsados)[0];
  } else if (divisoresUsados.size > 1) {
    resultado.divisorVirtual = '40/50';
  } else {
    resultado.divisorVirtual = normalizarTxt(resultado.dependencia).includes('emprendimiento') ? 40 : 50;
  }

  resultado.horasPresenciales       = redondear2(resultado.totalCreditosPresenciales);
  resultado.horasVirtuales2Cred     = redondear2(resultado.horasVirtuales2Cred);
  resultado.horasVirtuales3Cred     = redondear2(resultado.horasVirtuales3Cred);
  resultado.horasVirtualesOtrosCred = redondear2(resultado.horasVirtualesOtrosCred);

  resultado.totalHorasVirtuales = redondear2(
    resultado.horasVirtuales2Cred + resultado.horasVirtuales3Cred + resultado.horasVirtualesOtrosCred
  );

  // Preparación: 1h si es EMPRENDIMIENTO o Medio Tiempo; 2h para el resto
  resultado.esEmprendimiento = normalizarTxt(resultado.dependencia).includes('emprendimiento');
  resultado.motivoPreparacion = resultado.esEmprendimiento
    ? 'Emprendimiento'
    : (resultado.esMedioTiempo ? 'Medio Tiempo' : 'Tiempo Completo');

  if (resultado.totalGrupos > 0) {
    resultado.horasPreparacion = (resultado.esMedioTiempo || resultado.esEmprendimiento) ? 1 : 2;
  }

  // Tutoría: +1h si tiene al menos una asignatura virtual
  resultado.horasTutoria = resultado.gruposVirtuales > 0 ? 1 : 0;

  // Suma total incluyendo Funciones Sustantivas
  resultado.totalHoras = redondear2(
    resultado.horasPresenciales +
    resultado.totalHorasVirtuales +
    resultado.horasPreparacion +
    resultado.horasTutoria +
    resultado.horasFuncionesSustantivas
  );

  resultado.sobrecargado = resultado.totalHoras > resultado.limiteHoras;
  resultado.estadoCarga = resultado.sobrecargado ? 'Sobrecargado' : 'Estable';

  const diffDisponibles = redondear2(resultado.limiteHoras - resultado.totalHoras);
  resultado.horasDisponibles = diffDisponibles;
  resultado.tieneHorasDisponibles = diffDisponibles >= 0;
  resultado.textoHorasDisponibles = diffDisponibles < 0
    ? 'No tiene horas disponibles'
    : `${diffDisponibles} h`;

  return resultado;
}

/**
 * Asigna una misma tarea a múltiples registros (Docentes o LITEs),
 * dispara sus alertas individuales y envía un correo resumen de confirmación al remitente.
 */
function asignarTareaATodos(listaPayloads, infoResumen) {
  if (!listaPayloads || listaPayloads.length === 0) {
    throw new Error('No hay destinatarios seleccionados para asignar la tarea.');
  }

  let ultimoEstadoApp = null;
  const destinatariosNotificados = [];

  for (let i = 0; i < listaPayloads.length; i++) {
    const payload = listaPayloads[i];
    ultimoEstadoApp = saveRegistro(payload, infoResumen.loggedUser, infoResumen.userName);
    destinatariosNotificados.push(
      `• ${payload.nombre}${payload.correo ? ' (' + payload.correo + ')' : ' (Sin correo)'}`
    );
  }

  if (infoResumen.enviarAlerta && infoResumen.loggedUser && infoResumen.loggedUser.includes('@')) {
    const fechaTxt = infoResumen.fecha ? ` con fecha límite ${infoResumen.fecha}` : '';
    const asunto = `Confirmación: Le asignaste a todos la siguiente tarea "${infoResumen.textoTarea}"`;
    const cuerpo =
      `Hola ${infoResumen.userName},\n\n` +
      `Le asignaste a todos (${listaPayloads.length} ${infoResumen.etiquetaGrupo}) la siguiente tarea: "${infoResumen.textoTarea}"${fechaTxt}.\n\n` +
      `Destinatarios incluidos:\n${destinatariosNotificados.join('\n')}\n\n` +
      `Cada destinatario con correo registrado recibió su notificación individual y el sistema enviará el recordatorio automático un día antes de la fecha límite.`;

    MailApp.sendEmail(infoResumen.loggedUser, asunto, cuerpo);
  }

  return ultimoEstadoApp || getAppData();
}