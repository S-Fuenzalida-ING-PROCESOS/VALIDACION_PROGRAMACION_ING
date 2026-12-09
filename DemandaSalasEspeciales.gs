/************************************************************
 * ANALISIS 7: DEMANDA DE SALAS ESPECIALES
 *
 * Submenú "Demanda Salas Especiales" dentro de "Revisiones Horario".
 *
 * Para cada valor único solicitado en las columnas
 *   Sala especial CLAS / AYUD / LAB   → clasificación CLASES
 *   Sala especial PRUEB / EXAM        → clasificación PRUEBAS
 * calcula la demanda:
 *
 * - CLASES: horas semanales (bloques académicos) de CLAS, AYUD y
 *   LAB/TALLER programadas en Lunes..Viernes para las filas que piden
 *   esa sala en el tipo correspondiente.
 * - PRUEBAS: cantidad y horas de evaluaciones programadas en las
 *   columnas de fecha. Una prueba es "adicional" si cae en un bloque
 *   (CLAS, AYUD o LAB/TALLER) que NO tiene ya esa misma sala semanal;
 *   si el bloque ya la tiene, la prueba queda cubierta y no suma
 *   demanda nueva. Las pruebas TARDE siempre son adicionales.
 * - Simultaneidad: máximo de salas de ese tipo ocupadas a la vez,
 *   en la semana tipo (clases) y en un mismo día (evaluaciones).
 *
 * Reglas:
 * - Solo filas con CURSO MANDANTE = "SI" (las secciones ligadas
 *   no mandantes comparten sala y horario con su mandante).
 * - Las salas se agrupan por nombre normalizado (sin tildes, espacios
 *   ni mayúsculas/minúsculas): "L. ELECTR" y "L.ELECTR" son la misma.
 * - Cupos: si la fila tiene LC / LISTA CRUZADA, se suman los cupos de
 *   todas las filas con la misma LC y sección.
 *
 * Output:
 *   DEMANDA SALAS ESP RESUMEN     → una fila por sala especial
 *   DEMANDA SALAS ESP DETALLE     → una fila por sección y sala
 *   DEMANDA SALAS ESP CALENDARIO  → cada bloque semanal y evaluación
 *
 * Requiere el script maestro (Código.gs): getSourceSheet_,
 * detectHeaderRow_, buildWeeklyScheduleByDayType_,
 * findEvaluationDateColumns_, collectScheduledEvaluations_,
 * countAcademicBlocks_, normalizeRoom_, formatOutput_, etc.
 ************************************************************/

const DEMANDA_SALAS_CONFIG = {
  OUTPUT_RESUMEN: 'DEMANDA SALAS ESP RESUMEN',
  OUTPUT_DETALLE: 'DEMANDA SALAS ESP DETALLE',
  OUTPUT_CALENDARIO: 'DEMANDA SALAS ESP CALENDARIO',

  // Tipos semanales: clave interna → columna de sala especial.
  WEEKLY_TYPES: ['CLAS', 'AYUD', 'LABT'],

  // Valores que no son una sala especial y se ignoran si aparecen.
  IGNORED_VALUES: ['', 'NO', 'N/A', 'NA', '-', 'SALA NORMAL', 'NINGUNA']
};

/************************************************************
 * MENÚ
 ************************************************************/

// Submenú que se agrega dentro de "Revisiones Horario" (ver onOpen en Código.gs).
function crearSubmenuDemandaSalasEspeciales_(ui) {
  return ui.createMenu('Demanda Salas Especiales')
    .addItem('Calcular demanda de todas las salas especiales', 'calcularDemandaSalasEspeciales')
    .addItem('Calcular demanda de una sala especial...', 'calcularDemandaUnaSalaEspecial');
}

function calcularDemandaSalasEspeciales() {
  ejecutarDemandaSalasEspeciales_(null);
}

function calcularDemandaUnaSalaEspecial() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt(
    'Demanda de una sala especial',
    'Escribe el nombre de la sala tal como aparece en el MAESTRO.\n' +
    'Ej: SALA CON ENCHUFE INDIVIDUAL, L.COMP-01, L.CS.ING.',
    ui.ButtonSet.OK_CANCEL
  );

  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const roomText = safeStr_(resp.getResponseText());
  if (!roomText) {
    ui.alert('No se indicó ninguna sala.');
    return;
  }

  ejecutarDemandaSalasEspeciales_(normalizeRoom_(roomText), roomText);
}

/************************************************************
 * PROCESO PRINCIPAL
 ************************************************************/

function ejecutarDemandaSalasEspeciales_(onlyRoomKey, onlyRoomText) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const values = sh.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(values, 'HORAS_SALAS');
  const headers = values[headerRowIdx];
  const dataRows = values.slice(headerRowIdx + 1);

  const idx = buildIndexesDemandaSalas_(headers);
  validateIndexesDemandaSalas_(idx);

  const dateCols = findEvaluationDateColumns_(headers, idx.scheduleDays);
  const cuposByRowKey = buildCuposPorLigaDemanda_(dataRows, headerRowIdx, idx);

  const result = computeDemandaSalas_(dataRows, headerRowIdx, idx, dateCols, cuposByRowKey);

  if (onlyRoomKey) {
    if (!result.rooms[onlyRoomKey]) {
      const disponibles = Object.keys(result.rooms)
        .map(k => result.rooms[k].label)
        .sort()
        .join('\n');
      SpreadsheetApp.getUi().alert(
        `No hay solicitudes de "${onlyRoomText}" en filas mandantes.\n\nSalas solicitadas:\n${disponibles}`
      );
      return;
    }
    const filtered = {};
    filtered[onlyRoomKey] = result.rooms[onlyRoomKey];
    result.rooms = filtered;
    result.detail = result.detail.filter(d => d.roomKey === onlyRoomKey);
    result.calendar = result.calendar.filter(c => c.roomKey === onlyRoomKey);
  }

  writeDemandaSalasResumen_(ss, result, onlyRoomText);
  writeDemandaSalasDetalle_(ss, result);
  writeDemandaSalasCalendario_(ss, result);

  ss.setActiveSheet(ss.getSheetByName(DEMANDA_SALAS_CONFIG.OUTPUT_RESUMEN));
}

/************************************************************
 * CÁLCULO
 ************************************************************/

function computeDemandaSalas_(dataRows, headerRowIdx, idx, dateCols, cuposByRowKey) {
  const rooms = {};    // roomKey → acumulados
  const detail = [];   // filas sección × sala
  const calendar = []; // bloques semanales y evaluaciones

  const roomColByType = {
    CLAS: idx.salaEspecialClas,
    AYUD: idx.salaEspecialAyud,
    LABT: idx.salaEspecialLab,
    PRUEB: idx.salaEspecialPrueb,
    EXAM: idx.salaEspecialExam
  };

  dataRows.forEach((row, localIdx) => {
    const sheetRowNumber = headerRowIdx + 2 + localIdx;

    if (normalizeText_(row[idx.cursoMandante]) !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const titulo = safeStr_(row[idx.titulo]);
    const secciones = safeStr_(row[idx.secciones]);
    if (!codigo && !titulo && !secciones) return;

    const rowKey = String(sheetRowNumber);
    const liga = idx.listaCruzada >= 0 ? safeStr_(row[idx.listaCruzada]) : '';
    const cupos = cuposByRowKey[rowKey] || 0;

    // Sala solicitada por tipo en esta fila.
    const requested = {};
    Object.keys(roomColByType).forEach(type => {
      const col = roomColByType[type];
      const raw = col >= 0 ? safeStr_(row[col]) : '';
      requested[type] = isSpecialRoomValue_(raw) ? { raw, key: normalizeRoom_(raw) } : null;
    });

    const anyRequest = Object.keys(requested).some(t => requested[t]);
    if (!anyRequest) return;

    const weeklyByDayType = buildWeeklyScheduleByDayType_(row, idx.scheduleDays);
    const evaluations = dateCols.length ? collectScheduledEvaluations_(row, dateCols) : [];

    // Una entrada de detalle por cada sala distinta pedida en la fila.
    const detailByRoom = {};
    const getDetail = req => {
      if (!detailByRoom[req.key]) {
        detailByRoom[req.key] = {
          roomKey: req.key,
          room: req.raw,
          sheetRowNumber,
          codigo,
          titulo,
          secciones,
          liga,
          cupos,
          tipos: [],
          horas: { CLAS: 0, AYUD: 0, LABT: 0 },
          nPruebas: 0,
          hPruebas: 0,
          hPruebasAdic: 0,
          nExam: 0,
          hExam: 0,
          obs: []
        };
      }
      return detailByRoom[req.key];
    };

    // ---- CLASES (semanal)
    DEMANDA_SALAS_CONFIG.WEEKLY_TYPES.forEach(type => {
      const req = requested[type];
      if (!req) return;

      const d = getDetail(req);
      d.tipos.push(typeLabel_(type));

      REV_DAYS.forEach(day => {
        (weeklyByDayType[day.key][type] || []).forEach(ev => {
          const blocks = countAcademicBlocks_(ev.start, ev.end);
          d.horas[type] += blocks;

          calendar.push({
            roomKey: req.key,
            room: req.raw,
            clasificacion: 'CLASES',
            tipo: typeLabel_(type),
            cuando: day.label,
            orden: REV_DAYS.indexOf(day),
            grupo: day.key,
            start: ev.start,
            end: ev.end,
            horas: blocks,
            codigo,
            titulo,
            secciones,
            liga,
            cupos,
            adicional: '',
            rowKey
          });
        });
      });

      if (d.horas[type] === 0) {
        addUniqueObs_(d, `Pide ${req.raw} en ${typeLabel_(type)}, pero no tiene ${typeLabel_(type)} programada en el horario semanal.`);
      }
    });

    // ---- PRUEBAS Y EXAMEN (fechas)
    ['PRUEB', 'EXAM'].forEach(kind => {
      const req = requested[kind];
      if (!req) return;

      const d = getDetail(req);
      d.tipos.push(kind);

      const evs = evaluations.filter(ev => (kind === 'EXAM' ? ev.type === 'EXAM' : ev.type !== 'EXAM'));

      evs.forEach(ev => {
        const blocks = countAcademicBlocks_(ev.start, ev.end);
        let adicional = 'SI';

        if (kind === 'PRUEB') {
          const weeklyReq = requested[ev.type];
          const cubierta = DEMANDA_SALAS_CONFIG.WEEKLY_TYPES.includes(ev.type) &&
            weeklyReq && weeklyReq.key === req.key;
          adicional = cubierta ? `NO (cubierta por ${typeLabel_(ev.type)})` : 'SI';

          d.nPruebas += 1;
          d.hPruebas += blocks;
          if (!cubierta) d.hPruebasAdic += blocks;
        } else {
          d.nExam += 1;
          d.hExam += blocks;
        }

        calendar.push({
          roomKey: req.key,
          room: req.raw,
          clasificacion: 'PRUEBAS',
          tipo: kind === 'EXAM' ? 'EXAM' : `PRUEBA en ${typeLabel_(ev.type)}`,
          cuando: ev.headerLabel,
          orden: 100 + ev.colIndex,
          grupo: 'COL' + ev.colIndex,
          start: ev.start,
          end: ev.end,
          horas: blocks,
          codigo,
          titulo,
          secciones,
          liga,
          cupos,
          adicional,
          rowKey
        });
      });

      if (!evs.length) {
        addUniqueObs_(d, `Pide ${req.raw} para ${kind === 'EXAM' ? 'EXAMEN' : 'PRUEBAS'}, pero no hay ${kind === 'EXAM' ? 'EXAM' : 'pruebas'} programadas en las fechas.`);
      }
    });

    Object.keys(detailByRoom).forEach(k => detail.push(detailByRoom[k]));
  });

  // ---- Acumulados por sala
  detail.forEach(d => {
    if (!rooms[d.roomKey]) {
      rooms[d.roomKey] = {
        roomKey: d.roomKey,
        label: d.room,
        labelCounts: {},
        secc: { CLAS: 0, AYUD: 0, LABT: 0, PRUEB: 0, EXAM: 0 },
        horas: { CLAS: 0, AYUD: 0, LABT: 0 },
        nPruebas: 0,
        hPruebas: 0,
        hPruebasAdic: 0,
        nExam: 0,
        hExam: 0,
        maxCupos: 0,
        picoSemanal: { max: 0, label: '' },
        picoEval: { max: 0, label: '' }
      };
    }
    const r = rooms[d.roomKey];
    r.labelCounts[d.room] = (r.labelCounts[d.room] || 0) + 1;

    if (d.tipos.includes('CLAS')) r.secc.CLAS++;
    if (d.tipos.includes('AYUD')) r.secc.AYUD++;
    if (d.tipos.includes('LAB/TALLER')) r.secc.LABT++;
    if (d.tipos.includes('PRUEB')) r.secc.PRUEB++;
    if (d.tipos.includes('EXAM')) r.secc.EXAM++;

    r.horas.CLAS += d.horas.CLAS;
    r.horas.AYUD += d.horas.AYUD;
    r.horas.LABT += d.horas.LABT;
    r.nPruebas += d.nPruebas;
    r.hPruebas += d.hPruebas;
    r.hPruebasAdic += d.hPruebasAdic;
    r.nExam += d.nExam;
    r.hExam += d.hExam;
    r.maxCupos = Math.max(r.maxCupos, d.cupos);
  });

  // Nombre visible: la variante más usada.
  Object.keys(rooms).forEach(k => {
    const r = rooms[k];
    r.label = Object.keys(r.labelCounts).sort((a, b) => r.labelCounts[b] - r.labelCounts[a])[0];
  });

  // ---- Simultaneidad
  // Semanal: solo clases. Evaluaciones: solo las que generan demanda adicional.
  const groups = {};
  calendar.forEach(c => {
    const isEvalAdicional = c.clasificacion === 'PRUEBAS' && c.adicional === 'SI';
    if (c.clasificacion !== 'CLASES' && !isEvalAdicional) return;
    const key = c.roomKey + '||' + c.clasificacion + '||' + c.grupo;
    if (!groups[key]) groups[key] = [];
    groups[key].push(c);
  });

  Object.keys(groups).forEach(key => {
    const arr = groups[key];
    const peak = maxConcurrentIntervals_(arr);

    arr.forEach(c => {
      c.simultaneas = countOverlapping_(arr, c);
    });

    const first = arr[0];
    const target = first.clasificacion === 'CLASES' ? 'picoSemanal' : 'picoEval';
    const r = rooms[first.roomKey];
    if (peak.max > r[target].max) {
      r[target] = { max: peak.max, label: `${first.cuando} ${formatInterval_(peak.start, peak.end)}` };
    } else if (peak.max === r[target].max && peak.max > 0) {
      const extra = `${first.cuando} ${formatInterval_(peak.start, peak.end)}`;
      const parts = r[target].label.split('; ');
      if (parts.length < 3) r[target].label += '; ' + extra;
      else if (parts.length === 3) r[target].label += '; …';
    }
  });

  calendar.sort((a, b) =>
    a.roomKey.localeCompare(b.roomKey) ||
    a.orden - b.orden ||
    a.start - b.start ||
    a.codigo.localeCompare(b.codigo) ||
    String(a.secciones).localeCompare(String(b.secciones), undefined, { numeric: true })
  );

  return { rooms, detail, calendar };
}

/************************************************************
 * HELPERS
 ************************************************************/

function buildIndexesDemandaSalas_(headers) {
  const scheduleDays = {};
  REV_DAYS.forEach(day => {
    scheduleDays[day.key] = findScheduleDayIndex_(headers, day);
  });

  return {
    cursoMandante: findHeaderPreferFirst_(headers, ['CURSO MANDANTE']),
    codigo: findHeaderPreferFirst_(headers, ['CODIGO']),
    titulo: findHeaderPreferFirst_(headers, ['TITULO', 'TÍTULO']),
    secciones: findHeaderPreferFirst_(headers, ['SECCIONES', 'SECCION', 'SECCIÓN', 'SECC.']),
    cupos: findHeaderPreferFirst_(headers, ['CUPOS']),
    listaCruzada: findHeaderPreferFirst_(headers, ['LISTA CRUZADA', 'LC']),

    salaEspecialClas: findHeaderPreferFirst_(headers, ['Sala especial CLAS', 'SALA ESPECIAL CLAS']),
    salaEspecialAyud: findHeaderPreferFirst_(headers, ['Sala especial AYUD', 'SALA ESPECIAL AYUD']),
    salaEspecialLab: findHeaderPreferFirst_(headers, ['Sala especial LAB', 'SALA ESPECIAL LAB']),
    salaEspecialPrueb: findHeaderPreferFirst_(headers, ['Sala especial PRUEB', 'SALA ESPECIAL PRUEB']),
    salaEspecialExam: findHeaderPreferFirst_(headers, ['Sala especial EXAM', 'SALA ESPECIAL EXAM']),

    scheduleDays
  };
}

function validateIndexesDemandaSalas_(idx) {
  const missing = [];

  if (idx.cursoMandante < 0) missing.push('CURSO MANDANTE');
  if (idx.codigo < 0) missing.push('CODIGO');
  if (idx.titulo < 0) missing.push('TITULO');
  if (idx.secciones < 0) missing.push('SECCIONES');
  if (idx.cupos < 0) missing.push('CUPOS');
  if (idx.salaEspecialClas < 0) missing.push('Sala especial CLAS');
  if (idx.salaEspecialAyud < 0) missing.push('Sala especial AYUD');
  if (idx.salaEspecialLab < 0) missing.push('Sala especial LAB');
  if (idx.salaEspecialPrueb < 0) missing.push('Sala especial PRUEB');
  if (idx.salaEspecialExam < 0) missing.push('Sala especial EXAM');

  REV_DAYS.forEach(day => {
    if (idx.scheduleDays[day.key] < 0) missing.push(day.label);
  });

  if (missing.length) {
    throw new Error(
      'No se encontraron las siguientes columnas obligatorias para la demanda de salas especiales: ' +
      missing.join(', ')
    );
  }
}

function isSpecialRoomValue_(raw) {
  const norm = normalizeText_(raw);
  return !DEMANDA_SALAS_CONFIG.IGNORED_VALUES.map(normalizeText_).includes(norm);
}

// Cupos por fila: si tiene LC, suma todas las filas (mandantes o no) con la misma LC y sección.
function buildCuposPorLigaDemanda_(dataRows, headerRowIdx, idx) {
  const entries = [];

  dataRows.forEach((row, localIdx) => {
    const codigo = safeStr_(row[idx.codigo]);
    const secciones = safeStr_(row[idx.secciones]);
    if (!codigo && !secciones) return;

    entries.push({
      rowKey: String(headerRowIdx + 2 + localIdx),
      ligaKey: idx.listaCruzada >= 0 ? normalizeText_(row[idx.listaCruzada]) : '',
      seccionKey: normalizeText_(secciones),
      cupos: parseRequiredBlocks_(row[idx.cupos])
    });
  });

  const totalByLiga = {};
  entries.forEach(e => {
    if (!e.ligaKey) return;
    const k = e.ligaKey + '||' + e.seccionKey;
    totalByLiga[k] = (totalByLiga[k] || 0) + e.cupos;
  });

  const out = {};
  entries.forEach(e => {
    out[e.rowKey] = e.ligaKey ? totalByLiga[e.ligaKey + '||' + e.seccionKey] : e.cupos;
  });

  return out;
}

// Máximo de intervalos superpuestos y el tramo donde ocurre.
function maxConcurrentIntervals_(items) {
  const points = [];
  items.forEach(it => {
    points.push({ t: it.start, d: 1 });
    points.push({ t: it.end, d: -1 });
  });
  // En el mismo instante, primero salen y luego entran (bordes que se tocan no se superponen).
  points.sort((a, b) => a.t - b.t || a.d - b.d);

  let cur = 0;
  let best = { max: 0, start: 0, end: 0 };

  for (let i = 0; i < points.length; i++) {
    cur += points[i].d;
    if (cur > best.max) {
      const next = points.slice(i + 1).find(p => p.t > points[i].t);
      best = { max: cur, start: points[i].t, end: next ? next.t : points[i].t };
    }
  }

  return best;
}

// Cuántos intervalos del grupo (incluido el propio) se superponen en algún instante con c.
function countOverlapping_(items, c) {
  const overlapping = items.filter(o => intervalsOverlap_(o, c));
  return maxConcurrentIntervals_(overlapping.map(o => ({
    start: Math.max(o.start, c.start),
    end: Math.min(o.end, c.end)
  }))).max;
}

/************************************************************
 * OUTPUT
 ************************************************************/

function getOrResetSheet_(ss, name) {
  let out = ss.getSheetByName(name);
  if (!out) out = ss.insertSheet(name);
  else {
    if (out.getFilter()) out.getFilter().remove();
    out.clear();
    out.clearConditionalFormatRules();
  }
  return out;
}

function writeDemandaSalasResumen_(ss, result, onlyRoomText) {
  const out = getOrResetSheet_(ss, DEMANDA_SALAS_CONFIG.OUTPUT_RESUMEN);

  const header = [
    'SALA ESPECIAL',
    'CLAS: secciones', 'CLAS: h/sem',
    'AYUD: secciones', 'AYUD: h/sem',
    'LAB: secciones', 'LAB: h/sem',
    'CLASES: total h/sem',
    'CLASES: máx. simultáneas', 'CLASES: cuándo',
    'PRUEB: secciones', 'PRUEB: n°', 'PRUEB: horas', 'PRUEB: horas adicionales',
    'EXAM: secciones', 'EXAM: n°', 'EXAM: horas',
    'EVAL: máx. simultáneas', 'EVAL: cuándo',
    'Máx. cupos de una sección'
  ];

  const rooms = Object.keys(result.rooms).map(k => result.rooms[k]);
  rooms.sort((a, b) =>
    (b.horas.CLAS + b.horas.AYUD + b.horas.LABT) - (a.horas.CLAS + a.horas.AYUD + a.horas.LABT) ||
    (b.hPruebasAdic + b.hExam) - (a.hPruebasAdic + a.hExam) ||
    a.label.localeCompare(b.label)
  );

  const rows = rooms.map(r => [
    r.label,
    r.secc.CLAS, r.horas.CLAS,
    r.secc.AYUD, r.horas.AYUD,
    r.secc.LABT, r.horas.LABT,
    r.horas.CLAS + r.horas.AYUD + r.horas.LABT,
    r.picoSemanal.max, r.picoSemanal.max >= 2 ? r.picoSemanal.label : '',
    r.secc.PRUEB, r.nPruebas, r.hPruebas, r.hPruebasAdic,
    r.secc.EXAM, r.nExam, r.hExam,
    r.picoEval.max, r.picoEval.max >= 2 ? r.picoEval.label : '',
    r.maxCupos
  ]);

  const titulo = onlyRoomText
    ? `Demanda de sala especial: ${onlyRoomText}`
    : 'Demanda de salas especiales (todas)';
  out.getRange(1, 1).setValue(titulo).setFontWeight('bold').setFontSize(12);
  out.getRange(2, 1).setValue(
    'Solo filas CURSO MANDANTE = SI. "Horas adicionales": pruebas fuera de un bloque que ya tiene esa sala. ' +
    'Simultáneas de evaluaciones: solo evaluaciones adicionales y exámenes, en un mismo día. ' +
    '"Cuándo" se muestra solo si hay 2 o más a la vez. Generado: ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy HH:mm')
  ).setFontColor('#666666');

  const headerRow = 4;
  out.getRange(headerRow, 1, 1, header.length).setValues([header]);

  if (rows.length) {
    out.getRange(headerRow + 1, 1, rows.length, header.length).setValues(rows);

    // Fila de totales (simultáneas y cupos no se suman).
    const totalRow = headerRow + rows.length + 1;
    const sumCols = [2, 3, 4, 5, 6, 7, 8, 11, 12, 13, 14, 15, 16, 17];
    out.getRange(totalRow, 1).setValue('TOTAL');
    sumCols.forEach(c => {
      const colLetter = columnLetter_(c);
      out.getRange(totalRow, c).setFormula(`=SUM(${colLetter}${headerRow + 1}:${colLetter}${totalRow - 1})`);
    });
    out.getRange(totalRow, 1, 1, header.length).setFontWeight('bold').setBackground('#EDEDED');
  }

  out.getRange(headerRow, 1, 1, header.length)
    .setFontWeight('bold')
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center')
    .setWrap(true);

  // Bandas de color: clases (azul) y pruebas (naranja).
  if (rows.length) {
    out.getRange(headerRow + 1, 2, rows.length, 9).setBackground('#EAF1FB');
    out.getRange(headerRow + 1, 11, rows.length, 9).setBackground('#FDF1E6');
  }

  out.setFrozenRows(headerRow);
  out.setFrozenColumns(1);
  out.setColumnWidth(1, 260);
  for (let c = 2; c <= header.length; c++) out.setColumnWidth(c, 95);
  out.setColumnWidth(10, 220);
  out.setColumnWidth(19, 220);
  out.setRowHeight(headerRow, 48);
}

function writeDemandaSalasDetalle_(ss, result) {
  const out = getOrResetSheet_(ss, DEMANDA_SALAS_CONFIG.OUTPUT_DETALLE);

  const header = [
    'SALA ESPECIAL', 'CODIGO', 'TITULO', 'SECCIONES', 'LC', 'CUPOS (liga)', 'TIPOS SOLICITADOS',
    'CLAS h/sem', 'AYUD h/sem', 'LAB h/sem',
    'PRUEB n°', 'PRUEB horas', 'PRUEB horas adicionales',
    'EXAM n°', 'EXAM horas',
    'FILA MAESTRO', 'OBS'
  ];

  const sorted = result.detail.slice().sort((a, b) =>
    labelOf_(result, a.roomKey).localeCompare(labelOf_(result, b.roomKey)) ||
    a.codigo.localeCompare(b.codigo) ||
    String(a.secciones).localeCompare(String(b.secciones), undefined, { numeric: true })
  );

  const rows = sorted.map(d => [
    labelOf_(result, d.roomKey), d.codigo, d.titulo, d.secciones, d.liga, d.cupos, d.tipos.join(', '),
    d.horas.CLAS, d.horas.AYUD, d.horas.LABT,
    d.nPruebas, d.hPruebas, d.hPruebasAdic,
    d.nExam, d.hExam,
    d.sheetRowNumber,
    d.obs.length ? d.obs.join('\n') : 'OK'
  ]);

  out.getRange(1, 1, 1, header.length).setValues([header]);
  if (rows.length) out.getRange(2, 1, rows.length, header.length).setValues(rows);
  formatOutput_(out, rows.length, header.length, header.length);
  out.setColumnWidth(1, 240);
  out.setColumnWidth(2, 90);
  out.setColumnWidth(3, 300);
  out.setColumnWidth(header.length, 420);
}

function writeDemandaSalasCalendario_(ss, result) {
  const out = getOrResetSheet_(ss, DEMANDA_SALAS_CONFIG.OUTPUT_CALENDARIO);

  const header = [
    'SALA ESPECIAL', 'CLASIFICACION', 'TIPO', 'DIA / FECHA', 'HORARIO', 'HORAS',
    'CODIGO', 'TITULO', 'SECCIONES', 'LC', 'CUPOS (liga)',
    '¿DEMANDA ADICIONAL?', 'SALAS SIMULTÁNEAS'
  ];

  const rows = result.calendar.map(c => [
    labelOf_(result, c.roomKey), c.clasificacion, c.tipo, c.cuando, formatInterval_(c.start, c.end), c.horas,
    c.codigo, c.titulo, c.secciones, c.liga, c.cupos,
    c.clasificacion === 'CLASES' ? '' : c.adicional,
    c.simultaneas == null ? '' : c.simultaneas
  ]);

  out.getRange(1, 1, 1, header.length).setValues([header]);
  if (rows.length) out.getRange(2, 1, rows.length, header.length).setValues(rows);

  out.getRange(1, 1, 1, header.length)
    .setFontWeight('bold')
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  out.setFrozenRows(1);

  if (rows.length) {
    out.getRange(1, 1, rows.length + 1, header.length).createFilter();

    // Resalta las filas con 2 o más salas simultáneas.
    const simRange = out.getRange(2, header.length, rows.length, 1);
    const rule = SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(2)
      .setBackground('#F4CCCC')
      .setRanges([simRange])
      .build();
    out.setConditionalFormatRules([rule]);
  }

  out.autoResizeColumns(1, header.length);
  out.setColumnWidth(1, 240);
  out.setColumnWidth(8, 300);
}

function labelOf_(result, roomKey) {
  const r = result.rooms[roomKey];
  return r ? r.label : roomKey;
}

function columnLetter_(col) {
  let s = '';
  let n = col;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
