/************************************************************
 * REVISIONES HORARIO - DISPONIBILIDAD, HORAS/SALAS, EVALUACIONES Y LAB/TALLER
 *
 * Menú:
 * 1) Revisar disponibilidad y topes profesores
 *    Output: REV DISP Y CONFL PROFES
 *
 * 2) Revisar horas y salas especiales
 *    Output: HORAS Y SALAS ESPECIALES
 *
 * 3) Revisar evaluaciones programadas
 *    Output: EVALUACIONES
 *
 * 4) Generar horarios LAB/TALLER profesores
 *    Output: una hoja por RUT PROFESOR LABT
 *
 * Submenús dentro de "Revisiones Horario":
 * - "Demanda Salas Especiales" (DemandaSalasEspeciales.gs)
 *    Output: DEMANDA SALAS ESP RESUMEN / DETALLE / CALENDARIO
 * - "Mapa de Calor Horario" (MapaCalorHorario.gs)
 *    Output: MAPA CALOR HORARIO / MAPA CALOR SALAS ESP / MAPA CALOR SALAS COMP
 *
 * Regla transversal:
 * - Todos los análisis consideran SOLO filas con CURSO MANDANTE = "SI".
 ************************************************************/

const REV_CONFIG = {
  // ID del documento externo que contiene la hoja MAESTRO.
  // Ejemplo de URL:
  // https://docs.google.com/spreadsheets/d/1AbCdEf...XYZ/edit
  // El ID es la parte entre /d/ y /edit.
  SOURCE_SPREADSHEET_ID: '1cmytVU4wEEMPz-E2Q7lJozkynGJCLpOHcIVRaemh1Pg',
  SOURCE_SHEET_NAME: 'MAESTRO',

  OUTPUT_PROFES: 'REV DISP Y CONFL PROFES',
  OUTPUT_HORAS_SALAS: 'HORAS Y SALAS ESPECIALES',
  OUTPUT_EVALUACIONES: 'EVALUACIONES',
  OUTPUT_MISMO_SEMESTRE: 'TOPES MISMO SEMESTRE',
  LABT_SHEET_PREFIX: 'LABT ',
  JORNADAS_SHEET_NAME: 'JORNADAS',
  SALAS_ESPECIALES_SHEET_NAME: 'SALAS ESPECIALES',

  HEADER_ROW: 0, // 0 = autodetectar. Si falla, usar número real de fila de encabezados.

  // Permite que bloques consecutivos con recreo cuenten como continuidad.
  // Ej: 10:30-11:20 + 11:30-12:20 cubre 10:30-12:20.
  MAX_INTERNAL_BREAK_MINUTES: 10,

  // Para TARDE, la regla indicada es 19:30-21:20.
  TARDE_START: '19:30',
  TARDE_END: '21:20',

  // Franjas no ideales para docentes en hoja JORNADAS.
  JORNADA_RESTRICTED_WINDOWS: [
    { label: '08:30-10:20', start: '08:30', end: '10:20' },
    { label: '17:30-19:30', start: '17:30', end: '19:30' }
  ],

  // Salas especiales no exclusivas. Se omiten en la revisión de topes porque
  // son etiquetas genéricas que pueden representar múltiples salas disponibles.
  NON_EXCLUSIVE_SPECIAL_ROOMS: [
    'SALA CON ENCHUFE INDIVIDUAL'
  ]
};

const REV_DAYS = [
  {
    key: 'lunes',
    label: 'Lunes',
    shortLabels: ['LUN', 'LU'],
    scheduleCandidates: ['Lunes'],
    availabilityCandidates: ['LUNES']
  },
  {
    key: 'martes',
    label: 'Martes',
    shortLabels: ['MAR', 'MA'],
    scheduleCandidates: ['Martes'],
    availabilityCandidates: ['MARTES']
  },
  {
    key: 'miercoles',
    label: 'Miércoles',
    shortLabels: ['MIE', 'MIÉ', 'MIERCOLES', 'MIÉRCOLES'],
    scheduleCandidates: ['Miercoles', 'Miércoles'],
    availabilityCandidates: ['MIERCOLES', 'MIÉRCOLES']
  },
  {
    key: 'jueves',
    label: 'Jueves',
    shortLabels: ['JUE', 'JU'],
    scheduleCandidates: ['Jueves'],
    availabilityCandidates: ['JUEVES']
  },
  {
    key: 'viernes',
    label: 'Viernes',
    shortLabels: ['VIE', 'VI'],
    scheduleCandidates: ['Viernes'],
    availabilityCandidates: ['VIERNES']
  }
];

const EXTRA_DATE_DAY_PREFIXES = [
  { key: 'sabado', label: 'Sábado', shortLabels: ['SAB', 'SÁB'] },
  { key: 'domingo', label: 'Domingo', shortLabels: ['DOM'] }
];

/************************************************************
 * MENÚ
 ************************************************************/

function onOpen() {
  const ui = SpreadsheetApp.getUi();

  ui.createMenu('Revisiones Horario')
    .addItem('Revisar disponibilidad y topes profesores', 'revisarDisponibilidadYConflictosProfesores')
    .addItem('Revisar horas y salas especiales', 'revisarHorasYSalasEspeciales')
    .addItem('Revisar evaluaciones programadas', 'revisarEvaluacionesProgramadas')
    .addItem('Generar horarios LAB/TALLER profesores', 'generarHorariosProfesoresLabT')
    .addItem('Revisar topes mismo semestre', 'revisarTopesMismoSemestre')
    .addItem('Revisar topes entre semestres', 'revisarTopesEntreSemestres')
    .addSeparator()
    // Submenús independientes (definidos en sus propios archivos).
    .addSubMenu(crearSubmenuDemandaSalasEspeciales_(ui))
    .addSubMenu(crearSubmenuMapaCalorHorario_(ui))
    .addToUi();
}

/************************************************************
 * ANALISIS 1:
 * DISPONIBILIDAD PROFESORES + TOPES PROFESOR + DISTRIBUCION CLAS
 ************************************************************/

function revisarDisponibilidadYConflictosProfesores() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const values = sh.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(values, 'PROFES');
  const headers = values[headerRowIdx];
  const dataRows = values.slice(headerRowIdx + 1);

  const idx = buildIndexesProfes_(headers);
  validateIndexesProfes_(idx);

  const jornadaRutSet = readJornadasRutSet_(ss);

  const rowsInfo = [];
  const events = [];

  dataRows.forEach((row, localIdx) => {
    const sheetRowNumber = headerRowIdx + 2 + localIdx;

    const cursoMandante = normalizeText_(row[idx.cursoMandante]);
    if (cursoMandante !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const titulo = safeStr_(row[idx.titulo]);
    const secciones = safeStr_(row[idx.secciones]);
    const rutDisplay = safeStr_(row[idx.rutProfesor1]);
    const rut = normalizeRut_(rutDisplay);

    const courseKey = buildCourseKey_(codigo, secciones);
    const rowKey = String(sheetRowNumber);

    const info = {
      rowKey,
      sheetRowNumber,
      codigo,
      titulo,
      secciones,
      rut,
      rutDisplay,
      courseKey,
      obs: []
    };

    if (!rut) {
      info.obs.push('Sin RUT PROFESOR 1; no se puede revisar disponibilidad ni topes.');
      rowsInfo.push(info);
      return;
    }

    const weeklyByDayType = buildWeeklyScheduleByDayType_(row, idx.scheduleDays);
    addClasDistributionObs_(info, row, idx, weeklyByDayType);

    const mainTeacherTypes = getMainTeacherTypesForProfesAnalysis_(row, idx, weeklyByDayType);

    REV_DAYS.forEach(day => {
      const availCol = idx.availabilityDays[day.key];
      const availText = safeStr_(row[availCol]);
      const availabilityIntervals = parseGenericIntervals_(availText);
      const mergedAvailability = mergeIntervals_(
        availabilityIntervals,
        REV_CONFIG.MAX_INTERNAL_BREAK_MINUTES
      );

      mainTeacherTypes.forEach(type => {
        const intervals = weeklyByDayType[day.key][type] || [];
        if (!intervals.length) return;

        intervals.forEach(interval => {
          const event = {
            rowKey,
            sheetRowNumber,
            rut,
            rutDisplay,
            codigo,
            titulo,
            secciones,
            courseKey,
            dayKey: day.key,
            dayLabel: day.label,
            type,
            typeLabel: typeLabel_(type),
            start: interval.start,
            end: interval.end,
            intervalLabel: formatInterval_(interval.start, interval.end)
          };

          events.push(event);

          if (!availabilityIntervals.length) {
            info.obs.push(
              `Disponibilidad no informada para ${day.label}; existe ${event.typeLabel} ${event.intervalLabel}.`
            );
          } else {
            const covered = isCoveredByAvailability_(interval, mergedAvailability);
            if (!covered) {
              info.obs.push(
                `${event.typeLabel} ${event.intervalLabel} en ${day.label} no está cubierta por disponibilidad ` +
                `(${availText || 'sin disponibilidad'}).`
              );
            }
          }

          addJornadaRestrictedWindowObs_(info, event, jornadaRutSet);
        });
      });
    });

    rowsInfo.push(info);
  });

  addTeacherOverlapObservations_(rowsInfo, events);
  writeOutputProfes_(ss, rowsInfo);
}

/************************************************************
 * ANALISIS 2:
 * HORAS PROGRAMADAS + TOPES/CAPACIDAD SALAS ESPECIALES
 ************************************************************/

function revisarHorasYSalasEspeciales() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const values = sh.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(values, 'HORAS_SALAS');
  const headers = values[headerRowIdx];
  const dataRows = values.slice(headerRowIdx + 1);

  const idx = buildIndexesHorasSalas_(headers);
  validateIndexesHorasSalas_(idx);

  const specialRoomCapacities = buildSpecialRoomCapacityMap_(ss);
  const cuposContext = buildCuposContextForCapacity_(dataRows, headerRowIdx, idx);

  const rowsInfo = [];
  const roomEvents = [];

  dataRows.forEach((row, localIdx) => {
    const sheetRowNumber = headerRowIdx + 2 + localIdx;

    const cursoMandante = normalizeText_(row[idx.cursoMandante]);
    if (cursoMandante !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const titulo = safeStr_(row[idx.titulo]);
    const secciones = safeStr_(row[idx.secciones]);

    if (!codigo && !titulo && !secciones) return;

    const rowKey = String(sheetRowNumber);
    const courseKey = buildCourseKey_(codigo, secciones);

    const required = {
      CLAS: parseRequiredBlocks_(row[idx.clasesProgramar]),
      AYUD: parseRequiredBlocks_(row[idx.ayudProgramar]),
      LABT: parseRequiredBlocks_(row[idx.labProgramar])
    };

    const specialRooms = {
      CLAS: safeStr_(row[idx.salaEspecialClas]),
      AYUD: safeStr_(row[idx.salaEspecialAyud]),
      LABT: safeStr_(row[idx.salaEspecialLab])
    };

    const totalCupos = cuposContext.totalByRowKey[rowKey] || 0;

    const scheduled = {
      CLAS: 0,
      AYUD: 0,
      LABT: 0
    };

    const info = {
      rowKey,
      sheetRowNumber,
      codigo,
      titulo,
      secciones,
      courseKey,
      obs: []
    };

    const weeklyByDayType = buildWeeklyScheduleByDayType_(row, idx.scheduleDays);

    REV_DAYS.forEach(day => {
      const dayTypes = weeklyByDayType[day.key];

      ['CLAS', 'AYUD', 'LABT'].forEach(type => {
        dayTypes[type].forEach(ev => {
          const blocks = countAcademicBlocks_(ev.start, ev.end);
          scheduled[type] += blocks;

          const room = specialRooms[type];

          if (room) {
            roomEvents.push({
              rowKey,
              sheetRowNumber,
              codigo,
              titulo,
              secciones,
              courseKey,
              dayKey: day.key,
              dayLabel: day.label,
              type: ev.type,
              typeLabel: typeLabel_(ev.type),
              room,
              roomKey: normalizeRoom_(room),
              start: ev.start,
              end: ev.end,
              intervalLabel: formatInterval_(ev.start, ev.end)
            });
          }
        });
      });
    });

    addHourCheckObs_(info, 'CLAS', required.CLAS, scheduled.CLAS);
    addHourCheckObs_(info, 'AYUD', required.AYUD, scheduled.AYUD);
    addHourCheckObs_(info, 'LABT', required.LABT, scheduled.LABT);

    addSpecialRoomCapacityObs_(info, specialRooms, totalCupos, specialRoomCapacities);

    rowsInfo.push(info);
  });

  addSpecialRoomOverlapObservations_(rowsInfo, roomEvents);
  writeOutputHorasSalas_(ss, rowsInfo);
}

/************************************************************
 * ANALISIS 3:
 * EVALUACIONES PROGRAMADAS
 ************************************************************/

function revisarEvaluacionesProgramadas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const values = sh.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(values, 'EVALUACIONES');
  const headers = values[headerRowIdx];
  const dataRows = values.slice(headerRowIdx + 1);

  const idx = buildIndexesEvaluaciones_(headers);
  validateIndexesEvaluaciones_(idx);

  const dateCols = findEvaluationDateColumns_(headers, idx.scheduleDays);

  if (!dateCols.length) {
    throw new Error('No se encontraron columnas de fechas para revisar evaluaciones.');
  }

  const rowsInfo = [];
  const evalConsistencyRecords = [];

  dataRows.forEach((row, localIdx) => {
    const sheetRowNumber = headerRowIdx + 2 + localIdx;

    const cursoMandante = normalizeText_(row[idx.cursoMandante]);
    if (cursoMandante !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const titulo = safeStr_(row[idx.titulo]);
    const secciones = safeStr_(row[idx.secciones]);

    if (!codigo && !titulo && !secciones) return;

    const examenRaw = safeStr_(row[idx.examen]);
    const horarioEvalRaw = safeStr_(row[idx.horarioEvaluaciones]);
    const cantidadRaw = safeStr_(row[idx.cantidadEvaluaciones]);

    const examenRequested = isYes_(examenRaw);
    const expectedEvalType = canonicalEvaluationPreference_(horarioEvalRaw);
    const requestedCount = parseRequiredBlocks_(cantidadRaw);

    const info = {
      rowKey: String(sheetRowNumber),
      sheetRowNumber,
      codigo,
      titulo,
      secciones,
      examen: examenRaw,
      horarioEvaluaciones: horarioEvalRaw,
      cantidadEvaluaciones: cantidadRaw,
      obs: []
    };

    const weeklyByDayType = buildWeeklyScheduleByDayType_(row, idx.scheduleDays);
    const scheduledEvaluations = collectScheduledEvaluations_(row, dateCols);
    evalConsistencyRecords.push({
      rowKey: info.rowKey,
      codigo,
      titulo,
      secciones,
      evaluations: scheduledEvaluations
    });

    const regularEvals = scheduledEvaluations.filter(ev => ev.type !== 'EXAM');
    const examEvals = scheduledEvaluations.filter(ev => ev.type === 'EXAM');

    evaluateRegularEvaluations_(
      info,
      requestedCount,
      expectedEvalType,
      horarioEvalRaw,
      regularEvals,
      weeklyByDayType
    );

    addTardeWithAyudSameDayObs_(info, regularEvals, weeklyByDayType);

    evaluateExam_(
      info,
      examenRequested,
      examenRaw,
      examEvals
    );

    rowsInfo.push(info);
  });

  addSameCodigoEvaluationConsistencyObservations_(rowsInfo, evalConsistencyRecords);
  writeOutputEvaluaciones_(ss, rowsInfo);
}

function evaluateRegularEvaluations_(info, requestedCount, expectedEvalType, horarioEvalRaw, regularEvals, weeklyByDayType) {
  let validCount = 0;

  if (requestedCount > 0 && !expectedEvalType) {
    info.obs.push(
      `Se solicitaron ${requestedCount} evaluación(es), pero HORARIO EVALUACIONES no indica un tipo reconocible ` +
      `(${horarioEvalRaw || 'vacío'}).`
    );
  }

  if (requestedCount === 0 && regularEvals.length > 0) {
    regularEvals.forEach(ev => {
      info.obs.push(
        `Evaluación no solicitada programada en ${ev.headerLabel}: ${ev.typeLabel} ${ev.intervalLabel}.`
      );
    });
    return;
  }

  regularEvals.forEach(ev => {
    if (!expectedEvalType) {
      info.obs.push(
        `Evaluación programada sin tipo solicitado reconocible en ${ev.headerLabel}: ` +
        `${ev.typeLabel} ${ev.intervalLabel}.`
      );
      return;
    }

    if (ev.type !== expectedEvalType) {
      info.obs.push(
        `Tipo de evaluación incorrecto en ${ev.headerLabel}: se programó ${ev.typeLabel} ${ev.intervalLabel}, ` +
        `pero se solicitó ${typeLabel_(expectedEvalType)}.`
      );
      return;
    }

    if (expectedEvalType === 'TARDE') {
      const tardeStart = timeToMinutes_(REV_CONFIG.TARDE_START);
      const tardeEnd = timeToMinutes_(REV_CONFIG.TARDE_END);

      if (ev.start !== tardeStart || ev.end !== tardeEnd) {
        info.obs.push(
          `TARDE con horario incorrecto en ${ev.headerLabel}: ${ev.intervalLabel}. ` +
          `Debe ser ${REV_CONFIG.TARDE_START}-${REV_CONFIG.TARDE_END}.`
        );
        return;
      }

      if (['martes', 'miercoles', 'viernes'].includes(ev.dayKey)) {
        info.obs.push(
          `TARDE programada en día no permitido (${ev.dayLabel}) en ${ev.headerLabel}: ${ev.intervalLabel}. ` +
          `TARDE no debe programarse martes, miércoles ni viernes.`
        );
        return;
      }

      if (!['lunes', 'jueves'].includes(ev.dayKey)) {
        info.obs.push(
          `TARDE programada en ${ev.dayLabel || 'día no reconocido'} en ${ev.headerLabel}: ${ev.intervalLabel}. ` +
          `Según la regla, TARDE solo debería usarse en días hábiles permitidos.`
        );
        return;
      }

      validCount++;
      return;
    }

    if (!ev.dayKey || !weeklyByDayType[ev.dayKey]) {
      info.obs.push(
        `No se pudo reconocer el día de la columna ${ev.headerLabel}; no se puede validar ` +
        `${ev.typeLabel} ${ev.intervalLabel}.`
      );
      return;
    }

    const sameDaySameType = weeklyByDayType[ev.dayKey][expectedEvalType] || [];
    const matchesWeekly = sameDaySameType.some(w => w.start === ev.start && w.end === ev.end);

    if (!matchesWeekly) {
      const weeklyText = sameDaySameType.length
        ? sameDaySameType.map(w => formatInterval_(w.start, w.end)).join(', ')
        : 'sin horario semanal de ese tipo';

      info.obs.push(
        `${ev.typeLabel} ${ev.intervalLabel} en ${ev.headerLabel} no coincide con el horario semanal ` +
        `de ${ev.typeLabel} para ${ev.dayLabel}. Horario semanal disponible: ${weeklyText}.`
      );
      return;
    }

    validCount++;
  });

  if (requestedCount > 0 && validCount < requestedCount) {
    info.obs.push(
      `Faltan ${requestedCount - validCount} evaluación(es) válida(s). ` +
      `Válidas encontradas: ${validCount}; requeridas: ${requestedCount}.`
    );
  }

  if (requestedCount > 0 && validCount > requestedCount) {
    info.obs.push(
      `Sobran ${validCount - requestedCount} evaluación(es) válida(s). ` +
      `Válidas encontradas: ${validCount}; requeridas: ${requestedCount}.`
    );
  }
}


function addTardeWithAyudSameDayObs_(info, regularEvals, weeklyByDayType) {
  regularEvals.forEach(ev => {
    if (ev.type !== 'TARDE') return;
    if (!ev.dayKey || !weeklyByDayType[ev.dayKey]) return;

    const ayudIntervals = weeklyByDayType[ev.dayKey].AYUD || [];
    if (!ayudIntervals.length) return;

    info.obs.push(
      `Observación TARDE/AYUD: existe evaluación TARDE en ${ev.headerLabel} ` +
      `y el curso también tiene AYUD el mismo día (${ev.dayLabel}): ` +
      `${ayudIntervals.map(a => formatInterval_(a.start, a.end)).join(', ')}.`
    );
  });
}

function evaluateExam_(info, examenRequested, examenRaw, examEvals) {
  if (examenRequested && examEvals.length === 0) {
    info.obs.push(`EXAMEN solicitado (${examenRaw || 'SI'}), pero no se encontró ningún EXAM programado.`);
    return;
  }

  if (!examenRequested && examEvals.length > 0) {
    examEvals.forEach(ev => {
      info.obs.push(
        `EXAM no solicitado programado en ${ev.headerLabel}: EXAM ${ev.intervalLabel}.`
      );
    });
    return;
  }

  if (examenRequested && examEvals.length > 1) {
    info.obs.push(
      `EXAMEN solicitado, pero se encontraron ${examEvals.length} EXAM programados. Debe haber solo uno: ` +
      examEvals.map(ev => `${ev.headerLabel} ${ev.intervalLabel}`).join('; ') + `.`
    );
  }
}

function collectScheduledEvaluations_(row, dateCols) {
  const events = [];

  dateCols.forEach(colInfo => {
    const cellText = safeStr_(row[colInfo.index]);
    if (!cellText) return;

    const parsed = parseTypedIntervals_(cellText, ['CLAS', 'AYUD', 'LABT', 'TARDE', 'EXAM']);

    parsed.forEach(ev => {
      events.push({
        type: ev.type,
        typeLabel: typeLabel_(ev.type),
        start: ev.start,
        end: ev.end,
        intervalLabel: formatInterval_(ev.start, ev.end),
        colIndex: colInfo.index,
        headerLabel: colInfo.header,
        dayKey: colInfo.dayKey,
        dayLabel: colInfo.dayLabel
      });
    });
  });

  return events;
}

function addSameCodigoEvaluationConsistencyObservations_(rowsInfo, evalConsistencyRecords) {
  const infoByRowKey = {};
  rowsInfo.forEach(info => {
    infoByRowKey[info.rowKey] = info;
  });

  const byCodigo = {};
  evalConsistencyRecords.forEach(rec => {
    const codeKey = normalizeText_(rec.codigo);
    if (!codeKey) return;
    if (!byCodigo[codeKey]) byCodigo[codeKey] = [];
    byCodigo[codeKey].push(rec);
  });

  Object.keys(byCodigo).forEach(codeKey => {
    const group = byCodigo[codeKey].filter(rec => safeStr_(rec.secciones));
    if (group.length < 2) return;

    const signatures = group.map(rec => ({
      rec,
      map: countEvaluationSignaturesOriginal_(rec.evaluations),
      label: evaluationSignatureSummaryOriginal_(rec.evaluations)
    }));

    for (let i = 0; i < signatures.length; i++) {
      for (let j = i + 1; j < signatures.length; j++) {
        const a = signatures[i];
        const b = signatures[j];
        if (sameEvaluationSignatureMapOriginal_(a.map, b.map)) continue;

        const infoA = infoByRowKey[a.rec.rowKey];
        const infoB = infoByRowKey[b.rec.rowKey];

        addUniqueObs_(infoA,
          `Evaluaciones no coinciden entre secciones del mismo CODIGO ${a.rec.codigo}: ` +
          `sec. ${a.rec.secciones} tiene [${a.label}], pero sec. ${b.rec.secciones} tiene [${b.label}]. ` +
          `Las secciones de un mismo CODIGO deben tener evaluaciones en la misma fecha, tipo y horario.`
        );

        addUniqueObs_(infoB,
          `Evaluaciones no coinciden entre secciones del mismo CODIGO ${b.rec.codigo}: ` +
          `sec. ${b.rec.secciones} tiene [${b.label}], pero sec. ${a.rec.secciones} tiene [${a.label}]. ` +
          `Las secciones de un mismo CODIGO deben tener evaluaciones en la misma fecha, tipo y horario.`
        );
      }
    }
  });
}

function countEvaluationSignaturesOriginal_(evaluations) {
  const out = {};
  evaluations.forEach(ev => {
    const key = evaluationSignatureKeyOriginal_(ev);
    if (!out[key]) out[key] = { count: 0, label: evaluationSignatureLabelOriginal_(ev) };
    out[key].count++;
  });
  return out;
}

function evaluationSignatureKeyOriginal_(ev) {
  return [
    ev.type,
    normalizeText_(ev.headerLabel),
    ev.dayKey || '',
    ev.start,
    ev.end
  ].join('||');
}

function evaluationSignatureLabelOriginal_(ev) {
  return `${ev.headerLabel || 'fecha no reconocida'} ${ev.typeLabel || typeLabel_(ev.type)} ${ev.intervalLabel}`;
}

function evaluationSignatureSummaryOriginal_(evaluations) {
  if (!evaluations || !evaluations.length) return 'sin evaluaciones';
  return evaluations.map(evaluationSignatureLabelOriginal_).join('; ');
}

function sameEvaluationSignatureMapOriginal_(a, b) {
  const keys = new Set(Object.keys(a).concat(Object.keys(b)));
  for (const k of keys) {
    const ca = a[k] ? a[k].count : 0;
    const cb = b[k] ? b[k].count : 0;
    if (ca !== cb) return false;
  }
  return true;
}

/************************************************************
 * INDEXES: PROFESORES
 ************************************************************/

function buildIndexesProfes_(headers) {
  const scheduleDays = {};
  const availabilityDays = {};

  REV_DAYS.forEach(day => {
    scheduleDays[day.key] = findScheduleDayIndex_(headers, day);
    availabilityDays[day.key] = findAvailabilityDayIndex_(headers, day);
  });

  return {
    cursoMandante: findHeaderPreferFirst_(headers, ['CURSO MANDANTE']),
    codigo: findHeaderPreferFirst_(headers, ['CODIGO']),
    titulo: findHeaderPreferFirst_(headers, ['TITULO', 'TÍTULO']),
    secciones: findHeaderPreferFirst_(headers, ['SECCIONES', 'SECCION', 'SECCIÓN', 'SECC.']),
    rutProfesor1: findHeaderPreferFirst_(headers, ['RUT PROFESOR 1', 'RUT PROFESOR', 'RUT']),
    clasesProgramar: findHeaderPreferFirst_(headers, ['Clases A PROGRAMAR', 'CLASES A PROGRAMAR']),
    ayudProgramar: findHeaderPreferFirst_(headers, ['Ayudantías PROGRAMAR', 'Ayudantias PROGRAMAR', 'AYUDANTÍAS PROGRAMAR', 'AYUDANTIAS PROGRAMAR']),
    labProgramar: findHeaderPreferFirst_(headers, ['Laboratorios o Talleres PROGRAMAR', 'LABORATORIOS O TALLERES PROGRAMAR']),
    distribucionClas: findHeaderPreferFirst_(headers, [
      '2+1 o 3? (distribución horario de clases)',
      '2+1 o 3? (distribucion horario de clases)',
      '2+1 O 3? (DISTRIBUCIÓN HORARIO DE CLASES)',
      '2+1 O 3? (DISTRIBUCION HORARIO DE CLASES)'
    ]),
    scheduleDays,
    availabilityDays
  };
}

function validateIndexesProfes_(idx) {
  const missing = [];

  if (idx.cursoMandante < 0) missing.push('CURSO MANDANTE');
  if (idx.codigo < 0) missing.push('CODIGO');
  if (idx.titulo < 0) missing.push('TITULO');
  if (idx.secciones < 0) missing.push('SECCIONES');
  if (idx.rutProfesor1 < 0) missing.push('RUT PROFESOR 1');

  REV_DAYS.forEach(day => {
    if (idx.scheduleDays[day.key] < 0) missing.push(day.label);
    if (idx.availabilityDays[day.key] < 0) missing.push(day.label.toUpperCase());
  });

  if (missing.length) {
    throw new Error(
      'No se encontraron las siguientes columnas obligatorias para la revisión de profesores: ' +
      missing.join(', ')
    );
  }
}

/************************************************************
 * INDEXES: HORAS Y SALAS ESPECIALES
 ************************************************************/

function buildIndexesHorasSalas_(headers) {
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
    listaCruzada: findHeaderPreferFirst_(headers, ['LISTA CRUZADA']),

    clasesProgramar: findHeaderPreferFirst_(headers, ['Clases A PROGRAMAR', 'CLASES A PROGRAMAR']),
    ayudProgramar: findHeaderPreferFirst_(headers, ['Ayudantías PROGRAMAR', 'Ayudantias PROGRAMAR', 'AYUDANTÍAS PROGRAMAR', 'AYUDANTIAS PROGRAMAR']),
    labProgramar: findHeaderPreferFirst_(headers, ['Laboratorios o Talleres PROGRAMAR', 'LABORATORIOS O TALLERES PROGRAMAR']),

    salaEspecialClas: findHeaderPreferFirst_(headers, ['Sala especial CLAS', 'SALA ESPECIAL CLAS']),
    salaEspecialAyud: findHeaderPreferFirst_(headers, ['Sala especial AYUD', 'SALA ESPECIAL AYUD']),
    salaEspecialLab: findHeaderPreferFirst_(headers, ['Sala especial LAB', 'SALA ESPECIAL LAB']),

    distribucionClas: findHeaderPreferFirst_(headers, [
      '2+1 o 3? (distribución horario de clases)',
      '2+1 o 3? (distribucion horario de clases)',
      '2+1 O 3? (DISTRIBUCIÓN HORARIO DE CLASES)',
      '2+1 O 3? (DISTRIBUCION HORARIO DE CLASES)'
    ]),

    scheduleDays
  };
}

function validateIndexesHorasSalas_(idx) {
  const missing = [];

  if (idx.cursoMandante < 0) missing.push('CURSO MANDANTE');
  if (idx.codigo < 0) missing.push('CODIGO');
  if (idx.titulo < 0) missing.push('TITULO');
  if (idx.secciones < 0) missing.push('SECCIONES');
  if (idx.cupos < 0) missing.push('CUPOS');

  if (idx.clasesProgramar < 0) missing.push('Clases A PROGRAMAR');
  if (idx.ayudProgramar < 0) missing.push('Ayudantías PROGRAMAR');
  if (idx.labProgramar < 0) missing.push('Laboratorios o Talleres PROGRAMAR');

  if (idx.salaEspecialClas < 0) missing.push('Sala especial CLAS');
  if (idx.salaEspecialAyud < 0) missing.push('Sala especial AYUD');
  if (idx.salaEspecialLab < 0) missing.push('Sala especial LAB');

  REV_DAYS.forEach(day => {
    if (idx.scheduleDays[day.key] < 0) missing.push(day.label);
  });

  if (missing.length) {
    throw new Error(
      'No se encontraron las siguientes columnas obligatorias para la revisión de horas y salas: ' +
      missing.join(', ')
    );
  }
}

/************************************************************
 * INDEXES: EVALUACIONES
 ************************************************************/

function buildIndexesEvaluaciones_(headers) {
  const scheduleDays = {};

  REV_DAYS.forEach(day => {
    scheduleDays[day.key] = findScheduleDayIndex_(headers, day);
  });

  return {
    cursoMandante: findHeaderPreferFirst_(headers, ['CURSO MANDANTE']),
    codigo: findHeaderPreferFirst_(headers, ['CODIGO']),
    titulo: findHeaderPreferFirst_(headers, ['TITULO', 'TÍTULO']),
    secciones: findHeaderPreferFirst_(headers, ['SECCIONES', 'SECCION', 'SECCIÓN', 'SECC.']),

    examen: findHeaderPreferLast_(headers, [
      'EXAMEN (Sí o No)',
      'EXAMEN (Si o No)',
      'EXAMEN (SÍ O NO)',
      'EXAMEN (SI O NO)'
    ]),
    horarioEvaluaciones: findHeaderPreferLast_(headers, [
      'HORARIO EVALUACIONES (19:30 o en clases o en ayudantías)',
      'HORARIO EVALUACIONES (19:30 o en clases o en ayudantias)',
      'HORARIO EVALUACIONES (19:30 O EN CLASES O EN AYUDANTÍAS)',
      'HORARIO EVALUACIONES (19:30 O EN CLASES O EN AYUDANTIAS)'
    ]),
    cantidadEvaluaciones: findHeaderPreferLast_(headers, [
      'CANTIDAD EVALUACIONES (semestrales)',
      'CANTIDAD EVALUACIONES (SEMESTRALES)'
    ]),

    scheduleDays
  };
}

function validateIndexesEvaluaciones_(idx) {
  const missing = [];

  if (idx.cursoMandante < 0) missing.push('CURSO MANDANTE');
  if (idx.codigo < 0) missing.push('CODIGO');
  if (idx.titulo < 0) missing.push('TITULO');
  if (idx.secciones < 0) missing.push('SECCIONES');

  if (idx.examen < 0) missing.push('EXAMEN (Sí o No)');
  if (idx.horarioEvaluaciones < 0) missing.push('HORARIO EVALUACIONES (19:30 o en clases o en ayudantías)');
  if (idx.cantidadEvaluaciones < 0) missing.push('CANTIDAD EVALUACIONES (semestrales)');

  REV_DAYS.forEach(day => {
    if (idx.scheduleDays[day.key] < 0) missing.push(day.label);
  });

  if (missing.length) {
    throw new Error(
      'No se encontraron las siguientes columnas obligatorias para la revisión de evaluaciones: ' +
      missing.join(', ')
    );
  }
}


/************************************************************
 * ANALISIS PROFESORES: LAB-ONLY + JORNADAS
 ************************************************************/

function getMainTeacherTypesForProfesAnalysis_(row, idx, weeklyByDayType) {
  const types = ['CLAS'];

  // Regla especial: si el curso solo tiene horas programables en LAB/TALLER,
  // entonces el profesor principal dicta esos LAB/TALLER aunque no existan CLAS.
  const requiredClas = idx.clasesProgramar >= 0 ? parseRequiredBlocks_(row[idx.clasesProgramar]) : 0;
  const requiredAyud = idx.ayudProgramar >= 0 ? parseRequiredBlocks_(row[idx.ayudProgramar]) : 0;
  const requiredLabt = idx.labProgramar >= 0 ? parseRequiredBlocks_(row[idx.labProgramar]) : 0;

  const scheduledClas = countWeeklyBlocksByType_(weeklyByDayType, 'CLAS');
  const scheduledAyud = countWeeklyBlocksByType_(weeklyByDayType, 'AYUD');
  const scheduledLabt = countWeeklyBlocksByType_(weeklyByDayType, 'LABT');

  const onlyLabByRequired = requiredLabt > 0 && requiredClas === 0 && requiredAyud === 0;
  const onlyLabByScheduled = scheduledLabt > 0 && scheduledClas === 0 && scheduledAyud === 0;

  if ((onlyLabByRequired || onlyLabByScheduled) && !types.includes('LABT')) {
    types.push('LABT');
  }

  return types;
}

function countWeeklyBlocksByType_(weeklyByDayType, type) {
  let total = 0;

  REV_DAYS.forEach(day => {
    const intervals = weeklyByDayType[day.key] && weeklyByDayType[day.key][type]
      ? weeklyByDayType[day.key][type]
      : [];

    intervals.forEach(ev => {
      total += countAcademicBlocks_(ev.start, ev.end);
    });
  });

  return total;
}

function readJornadasRutSet_(ss) {
  const set = new Set();
  const sh = ss.getSheetByName(REV_CONFIG.JORNADAS_SHEET_NAME);

  if (!sh) return set;

  const values = sh.getDataRange().getDisplayValues();
  if (!values || !values.length) return set;

  let headerRow = -1;
  let rutCol = 0;
  const maxRows = Math.min(values.length, 10);

  for (let r = 0; r < maxRows; r++) {
    for (let c = 0; c < values[r].length; c++) {
      const h = normalizeText_(values[r][c]);
      if (h === 'RUT' || h.includes('RUT')) {
        headerRow = r;
        rutCol = c;
        break;
      }
    }
    if (headerRow >= 0) break;
  }

  const startRow = headerRow >= 0 ? headerRow + 1 : 0;

  for (let r = startRow; r < values.length; r++) {
    const rut = normalizeRut_(values[r][rutCol]);
    if (rut) set.add(rut);
  }

  return set;
}

function addJornadaRestrictedWindowObs_(info, event, jornadaRutSet) {
  if (!event || !event.rut || !jornadaRutSet || !jornadaRutSet.has(event.rut)) return;

  const hits = [];

  REV_CONFIG.JORNADA_RESTRICTED_WINDOWS.forEach(w => {
    const windowStart = timeToMinutes_(w.start);
    const windowEnd = timeToMinutes_(w.end);

    if (windowStart == null || windowEnd == null) return;

    if (event.start < windowEnd && windowStart < event.end) {
      hits.push(w.label);
    }
  });

  hits.forEach(label => {
    addUniqueObs_(
      info,
      `Alerta JORNADAS: docente asociado programado en ${event.typeLabel || typeLabel_(event.type)} ` +
      `${event.intervalLabel} el ${event.dayLabel}, franja no ideal ${label}. ` +
      `Puede permitirse solo si el docente dio consentimiento.`
    );
  });
}

/************************************************************
 * DISTRIBUCION CLAS: 3-juntas / 2+1-separadas
 ************************************************************/

function addClasDistributionObs_(info, row, idx, weeklyByDayType) {
  if (idx.distribucionClas == null || idx.distribucionClas < 0) return;

  const ruleRaw = safeStr_(row[idx.distribucionClas]);
  const rule = normalizeText_(ruleRaw);

  if (!rule) return;

  if (!rule.includes('3-JUNTAS') && !rule.includes('2+1-SEPARADAS')) return;

  const clasBlocksByDay = {};
  let totalClasBlocks = 0;

  REV_DAYS.forEach(day => {
    const intervals = weeklyByDayType[day.key].CLAS || [];
    const blocks = intervals.reduce((sum, ev) => sum + countAcademicBlocks_(ev.start, ev.end), 0);

    if (blocks > 0) {
      clasBlocksByDay[day.key] = {
        dayLabel: day.label,
        blocks,
        intervals: intervals.map(ev => formatInterval_(ev.start, ev.end)).join(', '),
        intervalObjs: intervals.map(ev => ({ start: ev.start, end: ev.end }))
      };
    }

    totalClasBlocks += blocks;
  });

  if (totalClasBlocks === 0) {
    info.obs.push(`Distribución CLAS ${ruleRaw}: no hay CLAS programadas.`);
    return;
  }

  const dayEntries = Object.keys(clasBlocksByDay).map(k => clasBlocksByDay[k]);
  const distributionText = dayEntries
    .map(x => `${x.dayLabel}: ${x.blocks} bloque(s) (${x.intervals})`)
    .join('; ');

  if (rule.includes('3-JUNTAS')) {
    const ok = dayEntries.length === 1 && dayEntries[0].blocks === 3;

    if (!ok) {
      info.obs.push(
        `Distribución CLAS incorrecta: se solicitó "3-juntas", pero la distribución es ${distributionText || 'sin CLAS'}.`
      );
      return;
    }

    const mergedClas = mergeIntervals_(dayEntries[0].intervalObjs || [], REV_CONFIG.MAX_INTERNAL_BREAK_MINUTES);
    const allowedStartsEnds = [
      { start: timeToMinutes_('10:30'), end: timeToMinutes_('13:20') },
      { start: timeToMinutes_('12:30'), end: timeToMinutes_('15:20') }
    ];
    const respectsIdealWindow = mergedClas.length === 1 && allowedStartsEnds.some(w =>
      mergedClas[0].start === w.start && mergedClas[0].end === w.end
    );

    if (!respectsIdealWindow) {
      info.obs.push(
        `Observación distribución CLAS: se solicitó "3-juntas" y hay 3 bloques juntos, ` +
        `pero idealmente deberían ser 10:30-13:20 o 12:30-15:20. Distribución: ${distributionText}.`
      );
    }

    return;
  }

  if (rule.includes('2+1-SEPARADAS')) {
    if (totalClasBlocks !== 3) {
      info.obs.push(
        `Distribución CLAS incorrecta: se solicitó "2+1-separadas", pero hay ${totalClasBlocks} bloque(s) CLAS. ` +
        `Distribución: ${distributionText || 'sin CLAS'}.`
      );
      return;
    }

    const blockCounts = dayEntries.map(x => x.blocks).sort((a, b) => a - b);
    const ok = dayEntries.length === 2 && blockCounts[0] === 1 && blockCounts[1] === 2;

    if (!ok) {
      info.obs.push(
        `Distribución CLAS incorrecta: se solicitó "2+1-separadas", pero la distribución es ${distributionText || 'sin CLAS'}.`
      );
      return;
    }

    const oneBlockDay = dayEntries.find(x => x.blocks === 1);
    const oneBlockMerged = oneBlockDay ? mergeIntervals_(oneBlockDay.intervalObjs || [], REV_CONFIG.MAX_INTERNAL_BREAK_MINUTES) : [];
    const idealStart = timeToMinutes_('12:30');
    const idealEnd = timeToMinutes_('13:20');
    const respectsIdealSingleBlock = oneBlockMerged.length === 1 &&
      oneBlockMerged[0].start === idealStart && oneBlockMerged[0].end === idealEnd;

    if (!respectsIdealSingleBlock) {
      info.obs.push(
        `Observación distribución CLAS: se solicitó "2+1-separadas", ` +
        `pero el bloque individual idealmente debería ser 12:30-13:20. Distribución: ${distributionText}.`
      );
    }
  }
}

/************************************************************
 * HORAS PROGRAMADAS
 ************************************************************/

function addHourCheckObs_(info, type, required, scheduled) {
  const label = typeLabel_(type);

  if (required === 0 && scheduled === 0) return;

  if (required === 0 && scheduled > 0) {
    info.obs.push(
      `${label}: no debería tener horas programadas, pero tiene ${scheduled} bloque(s) semanal(es) programado(s).`
    );
    return;
  }

  if (required > 0 && scheduled === required) return;

  if (required > 0 && scheduled < required) {
    info.obs.push(
      `${label}: faltan ${required - scheduled} bloque(s). Programado: ${scheduled}; requerido: ${required}.`
    );
    return;
  }

  if (required > 0 && scheduled > required) {
    info.obs.push(
      `${label}: sobran ${scheduled - required} bloque(s). Programado: ${scheduled}; requerido: ${required}.`
    );
  }
}

function parseRequiredBlocks_(value) {
  const s = safeStr_(value);
  if (!s) return 0;

  const cleaned = s.replace(',', '.').replace(/[^\d.]/g, '');
  if (!cleaned) return 0;

  const n = Number(cleaned);
  if (Number.isNaN(n)) return 0;

  return n;
}

function buildCuposContextForCapacity_(dataRows, headerRowIdx, idx) {
  const entries = [];

  dataRows.forEach((row, localIdx) => {
    const sheetRowNumber = headerRowIdx + 2 + localIdx;
    const rowKey = String(sheetRowNumber);
    const codigo = safeStr_(row[idx.codigo]);
    const secciones = safeStr_(row[idx.secciones]);
    const listaCruzada = idx.listaCruzada >= 0 ? safeStr_(row[idx.listaCruzada]) : '';
    const cupos = parseRequiredBlocks_(row[idx.cupos]);

    if (!codigo && !secciones && !listaCruzada) return;

    entries.push({
      rowKey,
      codigo,
      secciones,
      seccionKey: normalizeText_(secciones),
      listaCruzada,
      listaKey: normalizeText_(listaCruzada),
      cupos
    });
  });

  const totalByRowKey = {};

  entries.forEach(entry => {
    if (entry.listaKey) {
      totalByRowKey[entry.rowKey] = entries
        .filter(other => other.listaKey === entry.listaKey && other.seccionKey === entry.seccionKey)
        .reduce((sum, other) => sum + other.cupos, 0);
    } else {
      totalByRowKey[entry.rowKey] = entry.cupos;
    }
  });

  return { totalByRowKey };
}

function buildSpecialRoomCapacityMap_(ss) {
  const sh = ss.getSheetByName(REV_CONFIG.SALAS_ESPECIALES_SHEET_NAME);
  const result = {
    foundSheet: !!sh,
    capacityByRoomKey: {}
  };

  if (!sh) return result;

  const values = sh.getDataRange().getDisplayValues();
  if (!values || !values.length) return result;

  const headerRowIdx = detectSpecialRoomsHeaderRow_(values);
  if (headerRowIdx < 0) return result;

  const headers = values[headerRowIdx];
  const idxNombre = findHeaderPreferFirst_(headers, ['NOMBRE BANNER']);
  const idxCapacidad = findHeaderPreferFirst_(headers, ['CAPACIDAD']);

  if (idxNombre < 0 || idxCapacidad < 0) return result;

  values.slice(headerRowIdx + 1).forEach(row => {
    const room = safeStr_(row[idxNombre]);
    if (!room) return;

    const capacity = parseRequiredBlocks_(row[idxCapacidad]);
    if (!capacity) return;

    result.capacityByRoomKey[normalizeRoom_(room)] = capacity;
  });

  return result;
}

function detectSpecialRoomsHeaderRow_(values) {
  const maxRows = Math.min(values.length, 25);

  for (let r = 0; r < maxRows; r++) {
    const set = new Set(values[r].map(normalizeText_));
    if (set.has('NOMBRE BANNER') && set.has('CAPACIDAD')) return r;
  }

  return -1;
}

function addSpecialRoomCapacityObs_(info, specialRooms, totalCupos, specialRoomCapacities) {
  Object.keys(specialRooms).forEach(type => {
    const room = safeStr_(specialRooms[type]);
    if (!room) return;
    if (isNonExclusiveSpecialRoom_(room)) return;

    const label = typeLabel_(type);

    if (!specialRoomCapacities.foundSheet) {
      addUniqueObs_(
        info,
        `${label}: no se pudo validar capacidad de ${room} porque no existe la hoja ${REV_CONFIG.SALAS_ESPECIALES_SHEET_NAME}.`
      );
      return;
    }

    const capacity = specialRoomCapacities.capacityByRoomKey[normalizeRoom_(room)];

    if (!capacity) {
      addUniqueObs_(
        info,
        `${label}: no se encontró capacidad para sala especial ${room} en ${REV_CONFIG.SALAS_ESPECIALES_SHEET_NAME}. Cupos totales asociados: ${totalCupos}.`
      );
      return;
    }

    if (totalCupos > capacity) {
      addUniqueObs_(
        info,
        `${label}: posible sala especial insuficiente. Sala ${room} tiene capacidad ${capacity}, pero los cupos totales asociados por LISTA CRUZADA/sección son ${totalCupos}.`
      );
    }
  });
}

function countAcademicBlocks_(start, end) {
  const diff = end - start;

  if (diff <= 0) return 0;

  // Horarios típicos:
  // 50 min = 1 bloque.
  // 110 min = 2 bloques, porque incluye 10 min de recreo.
  // 170 min = 3 bloques, porque incluye dos recreos de 10 min.
  return Math.round((diff + REV_CONFIG.MAX_INTERNAL_BREAK_MINUTES) / 60);
}

/************************************************************
 * TOPES SALAS ESPECIALES
 ************************************************************/

function addSpecialRoomOverlapObservations_(rowsInfo, roomEvents) {
  const infoByRowKey = {};
  rowsInfo.forEach(info => {
    infoByRowKey[info.rowKey] = info;
  });

  const eventsByRoomDay = {};

  roomEvents.forEach(ev => {
    if (!ev.roomKey) return;
    if (isNonExclusiveSpecialRoom_(ev.room)) return;

    const key = ev.roomKey + '||' + ev.dayKey;
    if (!eventsByRoomDay[key]) eventsByRoomDay[key] = [];
    eventsByRoomDay[key].push(ev);
  });

  Object.keys(eventsByRoomDay).forEach(key => {
    const arr = eventsByRoomDay[key].sort((a, b) => a.start - b.start || a.end - b.end);

    for (let i = 0; i < arr.length; i++) {
      for (let j = i + 1; j < arr.length; j++) {
        const a = arr[i];
        const b = arr[j];

        if (b.start >= a.end) break;
        if (!intervalsOverlap_(a, b)) continue;

        // Misma fila o mismo CODIGO+SECCIONES no se considera conflicto.
        if (a.rowKey === b.rowKey) continue;
        if (a.courseKey === b.courseKey) continue;

        const overlapStart = Math.max(a.start, b.start);
        const overlapEnd = Math.min(a.end, b.end);
        const overlapLabel = formatInterval_(overlapStart, overlapEnd);

        const msgA =
          `Tope sala especial ${a.room} en ${a.dayLabel} ${overlapLabel}: ` +
          `${a.codigo} sec. ${a.secciones} (${a.typeLabel}) se superpone con ` +
          `${b.codigo} sec. ${b.secciones} (${b.typeLabel}).`;

        const msgB =
          `Tope sala especial ${b.room} en ${b.dayLabel} ${overlapLabel}: ` +
          `${b.codigo} sec. ${b.secciones} (${b.typeLabel}) se superpone con ` +
          `${a.codigo} sec. ${a.secciones} (${a.typeLabel}).`;

        addUniqueObs_(infoByRowKey[a.rowKey], msgA);
        addUniqueObs_(infoByRowKey[b.rowKey], msgB);
      }
    }
  });
}

/************************************************************
 * TOPES PROFESORES
 ************************************************************/

function addTeacherOverlapObservations_(rowsInfo, events) {
  const infoByRowKey = {};
  rowsInfo.forEach(info => {
    infoByRowKey[info.rowKey] = info;
  });

  const eventsByRutDay = {};

  events.forEach(ev => {
    if (!ev.rut) return;

    const key = ev.rut + '||' + ev.dayKey;
    if (!eventsByRutDay[key]) eventsByRutDay[key] = [];
    eventsByRutDay[key].push(ev);
  });

  Object.keys(eventsByRutDay).forEach(key => {
    const arr = eventsByRutDay[key].sort((a, b) => a.start - b.start || a.end - b.end);

    for (let i = 0; i < arr.length; i++) {
      for (let j = i + 1; j < arr.length; j++) {
        const a = arr[i];
        const b = arr[j];

        if (b.start >= a.end) break;
        if (!intervalsOverlap_(a, b)) continue;

        if (a.rowKey === b.rowKey) continue;
        if (a.courseKey === b.courseKey) continue;

        const overlapStart = Math.max(a.start, b.start);
        const overlapEnd = Math.min(a.end, b.end);
        const overlapLabel = formatInterval_(overlapStart, overlapEnd);

        const msgA =
          `Tope de profesor en ${a.dayLabel} ${overlapLabel}: ` +
          `${a.codigo} sec. ${a.secciones} se superpone con ${b.codigo} sec. ${b.secciones}.`;

        const msgB =
          `Tope de profesor en ${b.dayLabel} ${overlapLabel}: ` +
          `${b.codigo} sec. ${b.secciones} se superpone con ${a.codigo} sec. ${a.secciones}.`;

        addUniqueObs_(infoByRowKey[a.rowKey], msgA);
        addUniqueObs_(infoByRowKey[b.rowKey], msgB);
      }
    }
  });
}

/************************************************************
 * PARSEO DE HORARIOS
 ************************************************************/

function buildWeeklyScheduleByDayType_(row, scheduleDays) {
  const result = {};

  REV_DAYS.forEach(day => {
    result[day.key] = {
      CLAS: [],
      AYUD: [],
      LABT: [],
      TARDE: [],
      EXAM: []
    };

    const schedCol = scheduleDays[day.key];
    if (schedCol == null || schedCol < 0) return;

    const schedText = safeStr_(row[schedCol]);
    const intervals = parseTypedIntervals_(schedText, ['CLAS', 'AYUD', 'LABT', 'TARDE', 'EXAM']);

    intervals.forEach(ev => {
      if (!result[day.key][ev.type]) result[day.key][ev.type] = [];
      result[day.key][ev.type].push(ev);
    });
  });

  return result;
}

function parseTypedIntervals_(text, acceptedTypes) {
  const s = safeStr_(text);
  const out = [];

  if (!s) return out;

  const accepted = new Set(acceptedTypes);

  const re = /(CLAS|CLASE|CLASES|AYUD|AYUDANTIA|AYUDANTÍA|LAB\s*\/\s*TALLER|LAB\/TALLER|LABT|LAB|TALLER|TARDE|EXAM|EXAMEN)\s+(\d{1,2}:\d{2})\s*[-–—]\s*(\d{1,2}:\d{2})/gi;

  let m;
  while ((m = re.exec(s)) !== null) {
    const rawType = normalizeText_(m[1]);
    const type = canonicalType_(rawType);

    if (!accepted.has(type)) continue;

    const start = timeToMinutes_(m[2]);
    const end = timeToMinutes_(m[3]);

    if (start != null && end != null && end > start) {
      out.push({
        type,
        typeLabel: typeLabel_(type),
        start,
        end,
        intervalLabel: formatInterval_(start, end)
      });
    }
  }

  return out;
}

function parseGenericIntervals_(text) {
  const s = safeStr_(text);
  const out = [];

  const re = /(\d{1,2}:\d{2})\s*[-–—]\s*(\d{1,2}:\d{2})/g;

  let m;
  while ((m = re.exec(s)) !== null) {
    const start = timeToMinutes_(m[1]);
    const end = timeToMinutes_(m[2]);

    if (start != null && end != null && end > start) {
      out.push({ start, end });
    }
  }

  return out;
}

function canonicalType_(rawType) {
  const t = normalizeText_(rawType);

  if (t === 'CLAS' || t === 'CLASE' || t === 'CLASES') return 'CLAS';
  if (t === 'AYUD' || t === 'AYUDANTIA') return 'AYUD';

  if (
    t === 'LAB' ||
    t === 'LABT' ||
    t === 'TALLER' ||
    t === 'LAB/TALLER' ||
    t === 'LAB / TALLER'
  ) {
    return 'LABT';
  }

  if (t === 'TARDE') return 'TARDE';
  if (t === 'EXAM' || t === 'EXAMEN') return 'EXAM';

  return t;
}

function canonicalEvaluationPreference_(rawValue) {
  const t = normalizeText_(rawValue);

  if (!t) return '';

  if (t === 'CLAS' || t === 'CLASE' || t === 'CLASES' || t.includes('EN CLASE')) return 'CLAS';
  if (t === 'AYUD' || t === 'AYUDANTIA' || t === 'AYUDANTIAS' || t.includes('AYUD')) return 'AYUD';
  if (t === 'LAB' || t === 'LABT' || t === 'TALLER' || t.includes('LAB') || t.includes('TALLER')) return 'LABT';
  if (t === 'TARDE' || t.includes('19:30')) return 'TARDE';

  return '';
}

function typeLabel_(type) {
  if (type === 'CLAS') return 'CLAS';
  if (type === 'AYUD') return 'AYUD';
  if (type === 'LABT') return 'LAB/TALLER';
  if (type === 'TARDE') return 'TARDE';
  if (type === 'EXAM') return 'EXAM';
  return type;
}

/************************************************************
 * COLUMNAS DE FECHAS / DÍAS
 ************************************************************/

function findEvaluationDateColumns_(headers, scheduleDays) {
  const weeklyIndexes = Object.keys(scheduleDays).map(k => scheduleDays[k]).filter(i => i >= 0);
  const lastWeeklyDayCol = weeklyIndexes.length ? Math.max.apply(null, weeklyIndexes) : -1;

  const knownStaticNorm = new Set([
    'CURSO MANDANTE',
    'CODIGO',
    'TITULO',
    'SECCIONES',
    'EXAMEN (SI O NO)',
    'HORARIO EVALUACIONES (19:30 O EN CLASES O EN AYUDANTIAS)',
    'CANTIDAD EVALUACIONES (SEMESTRALES)',
    'LUNES',
    'MARTES',
    'MIERCOLES',
    'JUEVES',
    'VIERNES',
    'RUT PROFESOR 1',
    'CLASES A PROGRAMAR',
    'AYUDANTIAS PROGRAMAR',
    'LABORATORIOS O TALLERES PROGRAMAR',
    'SALA ESPECIAL CLAS',
    'SALA ESPECIAL AYUD',
    'SALA ESPECIAL LAB',
    '2+1 O 3? (DISTRIBUCION HORARIO DE CLASES)'
  ]);

  const cols = [];

  headers.forEach((h, i) => {
    const header = safeStr_(h);
    if (!header) return;
    if (i <= lastWeeklyDayCol) return;

    const norm = normalizeText_(header);
    if (knownStaticNorm.has(norm)) return;

    const dayInfo = headerToDayInfo_(header);

    if (dayInfo || looksLikeDateHeader_(header)) {
      cols.push({
        index: i,
        header,
        dayKey: dayInfo ? dayInfo.key : '',
        dayLabel: dayInfo ? dayInfo.label : ''
      });
    }
  });

  return cols;
}

function headerToDayInfo_(header) {
  const raw = safeStr_(header);
  const norm = normalizeText_(raw);

  const allDays = REV_DAYS.concat(EXTRA_DATE_DAY_PREFIXES);

  for (const day of allDays) {
    for (const prefix of day.shortLabels) {
      const p = normalizeText_(prefix);

      if (norm === p || norm.startsWith(p + ' ') || norm.startsWith(p + '.') || norm.startsWith(p + '-')) {
        return { key: day.key, label: day.label };
      }
    }
  }

  // Si el encabezado es una fecha con año, intentar derivar día.
  // Soporta formatos como 03/08/2026, 3-8-2026, 2026-08-03.
  const parsed = parseDateFromHeader_(raw);
  if (parsed) {
    const jsDay = parsed.getDay(); // 0 domingo, 1 lunes...
    const map = {
      0: { key: 'domingo', label: 'Domingo' },
      1: { key: 'lunes', label: 'Lunes' },
      2: { key: 'martes', label: 'Martes' },
      3: { key: 'miercoles', label: 'Miércoles' },
      4: { key: 'jueves', label: 'Jueves' },
      5: { key: 'viernes', label: 'Viernes' },
      6: { key: 'sabado', label: 'Sábado' }
    };
    return map[jsDay];
  }

  return null;
}

function looksLikeDateHeader_(header) {
  const s = safeStr_(header);
  const norm = normalizeText_(s);

  if (/\d{1,2}[\/\-]\d{1,2}([\/\-]\d{2,4})?/.test(s)) return true;
  if (/\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2}/.test(s)) return true;

  // Ej: lun 03 ago, mié 05 ago, jue 01 oct
  if (/(^|\s)(LUN|MAR|MIE|MIERCOLES|JUE|VIE|SAB|DOM)(\.|\s|-)/.test(norm) && /\d{1,2}/.test(norm)) {
    return true;
  }

  return false;
}

function parseDateFromHeader_(header) {
  const s = safeStr_(header);

  let m = s.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (m) {
    const d = Number(m[1]);
    const mo = Number(m[2]);
    let y = Number(m[3]);
    if (y < 100) y += 2000;
    return new Date(y, mo - 1, d);
  }

  m = s.match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    return new Date(y, mo - 1, d);
  }

  return null;
}

/************************************************************
 * DISPONIBILIDAD
 ************************************************************/

function mergeIntervals_(intervals, maxGapMinutes) {
  if (!intervals || !intervals.length) return [];

  const sorted = intervals
    .map(x => ({ start: x.start, end: x.end }))
    .sort((a, b) => a.start - b.start || a.end - b.end);

  const out = [sorted[0]];

  for (let i = 1; i < sorted.length; i++) {
    const cur = sorted[i];
    const last = out[out.length - 1];

    if (cur.start <= last.end + maxGapMinutes) {
      last.end = Math.max(last.end, cur.end);
    } else {
      out.push(cur);
    }
  }

  return out;
}

function isCoveredByAvailability_(clas, mergedAvailability) {
  return mergedAvailability.some(av => av.start <= clas.start && av.end >= clas.end);
}

/************************************************************
 * OUTPUT PROFESORES
 ************************************************************/

function writeOutputProfes_(ss, rowsInfo) {
  let out = ss.getSheetByName(REV_CONFIG.OUTPUT_PROFES);

  if (!out) {
    out = ss.insertSheet(REV_CONFIG.OUTPUT_PROFES);
  } else {
    out.clear();
  }

  const header = [
    'CODIGO',
    'TITULO',
    'SECCIONES',
    'RUT PROFESOR 1',
    'OBS'
  ];

  const rows = rowsInfo.map(info => {
    const obs = info.obs.length ? info.obs.join('\n') : 'OK';

    return [
      info.codigo,
      info.titulo,
      info.secciones,
      info.rutDisplay || info.rut,
      obs
    ];
  });

  out.getRange(1, 1, 1, header.length).setValues([header]);

  if (rows.length) {
    out.getRange(2, 1, rows.length, header.length).setValues(rows);
  }

  formatOutput_(out, rows.length, header.length, 5);
}

/************************************************************
 * OUTPUT HORAS Y SALAS
 ************************************************************/

function writeOutputHorasSalas_(ss, rowsInfo) {
  let out = ss.getSheetByName(REV_CONFIG.OUTPUT_HORAS_SALAS);

  if (!out) {
    out = ss.insertSheet(REV_CONFIG.OUTPUT_HORAS_SALAS);
  } else {
    out.clear();
  }

  const header = [
    'CODIGO',
    'TITULO',
    'SECCIONES',
    'OBS'
  ];

  const rows = rowsInfo.map(info => {
    const obs = info.obs.length ? info.obs.join('\n') : 'OK';

    return [
      info.codigo,
      info.titulo,
      info.secciones,
      obs
    ];
  });

  out.getRange(1, 1, 1, header.length).setValues([header]);

  if (rows.length) {
    out.getRange(2, 1, rows.length, header.length).setValues(rows);
  }

  formatOutput_(out, rows.length, header.length, 4);
}

/************************************************************
 * OUTPUT EVALUACIONES
 ************************************************************/

function writeOutputEvaluaciones_(ss, rowsInfo) {
  let out = ss.getSheetByName(REV_CONFIG.OUTPUT_EVALUACIONES);

  if (!out) {
    out = ss.insertSheet(REV_CONFIG.OUTPUT_EVALUACIONES);
  } else {
    out.clear();
  }

  const header = [
    'CODIGO',
    'TITULO',
    'SECCIONES',
    'EXAMEN (Sí o No)',
    'HORARIO EVALUACIONES (19:30 o en clases o en ayudantías)',
    'CANTIDAD EVALUACIONES (semestrales)',
    'OBS'
  ];

  const rows = rowsInfo.map(info => {
    const obs = info.obs.length ? info.obs.join('\n') : 'OK';

    return [
      info.codigo,
      info.titulo,
      info.secciones,
      info.examen,
      info.horarioEvaluaciones,
      info.cantidadEvaluaciones,
      obs
    ];
  });

  out.getRange(1, 1, 1, header.length).setValues([header]);

  if (rows.length) {
    out.getRange(2, 1, rows.length, header.length).setValues(rows);
  }

  formatOutput_(out, rows.length, header.length, 7);
}

/************************************************************
 * FORMATO OUTPUT
 ************************************************************/

function formatOutput_(sh, numRows, numCols, obsColNumber) {
  const totalRows = Math.max(numRows + 1, 1);

  sh.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');

  sh.setFrozenRows(1);

  if (numRows > 0) {
    const dataRange = sh.getRange(2, 1, numRows, numCols);
    dataRange.setWrap(true).setVerticalAlignment('top');

    const obsRange = sh.getRange(2, obsColNumber, numRows, 1);
    const obsValues = obsRange.getValues();

    const backgrounds = obsValues.map(r => {
      const obs = safeStr_(r[0]);
      return [obs === 'OK' ? '#D9EAD3' : '#F4CCCC'];
    });

    obsRange.setBackgrounds(backgrounds);
  }

  if (sh.getFilter()) {
    sh.getFilter().remove();
  }

  sh.getRange(1, 1, totalRows, numCols).createFilter();

  sh.autoResizeColumns(1, numCols);

  if (numCols >= 2) sh.setColumnWidth(2, 320);
  sh.setColumnWidth(obsColNumber, 750);
}


/************************************************************
 * ANALISIS 4:
 * HORARIOS PROFESORES LAB/TALLER + TOPES CON CLAS
 *
 * - Considera SOLO filas CURSO MANDANTE = SI.
 * - Genera una hoja por cada RUT PROFESOR LABT único.
 * - Los profesores LAB/TALLER se consideran con disponibilidad completa.
 * - Se revisan conflictos entre sus LAB/TALLER y, si además aparecen
 *   como RUT PROFESOR 1, sus CLAS.
 ************************************************************/

function generarHorariosProfesoresLabT() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const values = sh.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(values, 'LABT');
  const headers = values[headerRowIdx];
  const dataRows = values.slice(headerRowIdx + 1);

  const idx = buildIndexesLabT_(headers);
  validateIndexesLabT_(idx);

  const labtRutDisplayByRut = {};
  const teacherRowsByRut = {};
  const teacherEventsByRut = {};

  dataRows.forEach((row, localIdx) => {
    const sheetRowNumber = headerRowIdx + 2 + localIdx;

    const cursoMandante = normalizeText_(row[idx.cursoMandante]);
    if (cursoMandante !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const titulo = safeStr_(row[idx.titulo]);
    const secciones = safeStr_(row[idx.secciones]);
    const courseKey = buildCourseKey_(codigo, secciones);

    if (!codigo && !titulo && !secciones) return;

    const rutProf1Display = safeStr_(row[idx.rutProfesor1]);
    const rutProf1 = normalizeRut_(rutProf1Display);

    const labtRuts = parseRutList_(row[idx.rutProfesorLabt]);
    labtRuts.forEach(item => {
      if (!item.rut) return;
      labtRutDisplayByRut[item.rut] = item.display || item.rut;
    });

    REV_DAYS.forEach(day => {
      const schedCol = idx.scheduleDays[day.key];
      const schedText = safeStr_(row[schedCol]);
      if (!schedText) return;

      const clasIntervals = parseTypedIntervals_(schedText, ['CLAS']);
      const labtIntervals = parseTypedIntervals_(schedText, ['LABT']);

      if (rutProf1 && clasIntervals.length) {
        clasIntervals.forEach(ev => {
          addLabTScheduleEvent_(
            teacherRowsByRut,
            teacherEventsByRut,
            rutProf1,
            rutProf1Display,
            sheetRowNumber,
            codigo,
            secciones,
            titulo,
            courseKey,
            day,
            'CLAS',
            ev.start,
            ev.end
          );
        });
      }

      if (labtRuts.length && labtIntervals.length) {
        labtRuts.forEach(item => {
          labtIntervals.forEach(ev => {
            addLabTScheduleEvent_(
              teacherRowsByRut,
              teacherEventsByRut,
              item.rut,
              item.display,
              sheetRowNumber,
              codigo,
              secciones,
              titulo,
              courseKey,
              day,
              'LABT',
              ev.start,
              ev.end
            );
          });
        });
      }
    });
  });

  const labtRuts = Object.keys(labtRutDisplayByRut).sort(compareRutText_);

  if (!labtRuts.length) {
    SpreadsheetApp.getUi().alert('No se encontraron valores en RUT PROFESOR LABT para filas CURSO MANDANTE = SI.');
    return;
  }

  labtRuts.forEach(rut => {
    markLabTTeacherConflicts_(teacherEventsByRut[rut] || []);
  });

  clearOldLabTSheets_(ss);

  labtRuts.forEach(rut => {
    const rows = teacherRowsByRut[rut] || {};
    const display = labtRutDisplayByRut[rut] || rut;
    writeLabTTeacherSheet_(ss, rut, display, rows);
  });
}

function buildIndexesLabT_(headers) {
  const scheduleDays = {};

  REV_DAYS.forEach(day => {
    scheduleDays[day.key] = findScheduleDayIndex_(headers, day);
  });

  return {
    codigo: findHeaderPreferFirst_(headers, ['CODIGO']),
    titulo: findHeaderPreferFirst_(headers, ['TITULO', 'TÍTULO']),
    secciones: findHeaderPreferFirst_(headers, ['SECCIONES', 'SECCION', 'SECCIÓN', 'SECC.']),
    cursoMandante: findHeaderPreferFirst_(headers, ['CURSO MANDANTE']),
    rutProfesor1: findHeaderPreferFirst_(headers, ['RUT PROFESOR 1', 'RUT PROFESOR', 'RUT']),
    rutProfesorLabt: findHeaderPreferFirst_(headers, ['RUT PROFESOR LABT', 'RUT PROFESOR LAB/TALLER', 'RUT PROFESOR LAB', 'RUT PROFESOR TALLER']),
    scheduleDays
  };
}

function validateIndexesLabT_(idx) {
  const missing = [];

  if (idx.codigo < 0) missing.push('CODIGO');
  if (idx.titulo < 0) missing.push('TITULO');
  if (idx.secciones < 0) missing.push('SECCIONES');
  if (idx.cursoMandante < 0) missing.push('CURSO MANDANTE');
  if (idx.rutProfesor1 < 0) missing.push('RUT PROFESOR 1');
  if (idx.rutProfesorLabt < 0) missing.push('RUT PROFESOR LABT');

  REV_DAYS.forEach(day => {
    if (idx.scheduleDays[day.key] < 0) missing.push(day.label);
  });

  if (missing.length) {
    throw new Error(
      'No se encontraron las siguientes columnas obligatorias para horarios LAB/TALLER: ' +
      missing.join(', ')
    );
  }
}

function addLabTScheduleEvent_(teacherRowsByRut, teacherEventsByRut, rut, rutDisplay, sheetRowNumber, codigo, secciones, titulo, courseKey, day, type, start, end) {
  if (!rut) return;

  if (!teacherRowsByRut[rut]) teacherRowsByRut[rut] = {};
  if (!teacherEventsByRut[rut]) teacherEventsByRut[rut] = [];

  const rowKey = String(sheetRowNumber);

  if (!teacherRowsByRut[rut][rowKey]) {
    teacherRowsByRut[rut][rowKey] = {
      rowKey,
      sheetRowNumber,
      rut,
      rutDisplay,
      codigo,
      secciones,
      titulo,
      courseKey,
      dayCells: {
        lunes: [],
        martes: [],
        miercoles: [],
        jueves: [],
        viernes: []
      },
      typeSet: {},
      conflictDays: {},
      obs: []
    };
  }

  const scheduleRow = teacherRowsByRut[rut][rowKey];
  const intervalLabel = formatInterval_(start, end);
  const cellText = typeLabel_(type) + ' ' + intervalLabel;

  scheduleRow.dayCells[day.key].push(cellText);
  scheduleRow.typeSet[type] = true;

  const event = {
    rut,
    rutDisplay,
    rowKey,
    scheduleRow,
    sheetRowNumber,
    codigo,
    secciones,
    titulo,
    courseKey,
    dayKey: day.key,
    dayLabel: day.label,
    type,
    typeLabel: typeLabel_(type),
    start,
    end,
    intervalLabel,
    conflict: false,
    obs: []
  };

  teacherEventsByRut[rut].push(event);
}

function markLabTTeacherConflicts_(events) {
  const byDay = {};

  events.forEach(ev => {
    if (!byDay[ev.dayKey]) byDay[ev.dayKey] = [];
    byDay[ev.dayKey].push(ev);
  });

  Object.keys(byDay).forEach(dayKey => {
    const arr = byDay[dayKey].sort((a, b) => a.start - b.start || a.end - b.end);

    for (let i = 0; i < arr.length; i++) {
      for (let j = i + 1; j < arr.length; j++) {
        const a = arr[i];
        const b = arr[j];

        if (b.start >= a.end) break;
        if (!intervalsOverlap_(a, b)) continue;

        const overlapStart = Math.max(a.start, b.start);
        const overlapEnd = Math.min(a.end, b.end);
        const overlapLabel = formatInterval_(overlapStart, overlapEnd);

        const msgA =
          `Tope en ${a.dayLabel} ${overlapLabel}: ` +
          `${a.codigo} sec. ${a.secciones || '(sin sección)'} (${a.typeLabel}) se superpone con ` +
          `${b.codigo} sec. ${b.secciones || '(sin sección)'} (${b.typeLabel}).`;

        const msgB =
          `Tope en ${b.dayLabel} ${overlapLabel}: ` +
          `${b.codigo} sec. ${b.secciones || '(sin sección)'} (${b.typeLabel}) se superpone con ` +
          `${a.codigo} sec. ${a.secciones || '(sin sección)'} (${a.typeLabel}).`;

        a.conflict = true;
        b.conflict = true;
        a.obs.push(msgA);
        b.obs.push(msgB);

        a.scheduleRow.conflictDays[a.dayKey] = true;
        b.scheduleRow.conflictDays[b.dayKey] = true;
        addUniqueObs_(a.scheduleRow, msgA);
        addUniqueObs_(b.scheduleRow, msgB);
      }
    }
  });
}

function writeLabTTeacherSheet_(ss, rut, rutDisplay, rowsMap) {
  const sheetName = uniqueSheetName_(ss, sanitizeSheetName_(REV_CONFIG.LABT_SHEET_PREFIX + rutDisplay));
  const sh = ss.insertSheet(sheetName);

  const header = [
    'CODIGO',
    'SECCIONES',
    'TITULO',
    'Lunes',
    'Martes',
    'Miercoles',
    'Jueves',
    'Viernes',
    'HOUR TYPE',
    'OBS'
  ];

  const rows = Object.values(rowsMap)
    .sort(compareLabTScheduleRows_)
    .map(item => {
      return [
        item.codigo,
        item.secciones,
        item.titulo,
        joinDayCell_(item.dayCells.lunes),
        joinDayCell_(item.dayCells.martes),
        joinDayCell_(item.dayCells.miercoles),
        joinDayCell_(item.dayCells.jueves),
        joinDayCell_(item.dayCells.viernes),
        buildHourTypeLabel_(item.typeSet),
        item.obs.length ? item.obs.join('\n') : ''
      ];
    });

  sh.getRange(1, 1, 1, header.length).setValues([header]);

  if (rows.length) {
    sh.getRange(2, 1, rows.length, header.length).setValues(rows);
  }

  formatLabTTeacherSheet_(sh, Object.values(rowsMap).sort(compareLabTScheduleRows_), rows.length, header.length);
}

function formatLabTTeacherSheet_(sh, sortedRows, numRows, numCols) {
  const totalRows = Math.max(numRows + 1, 1);

  sh.getRange(1, 1, 1, numCols)
    .setFontWeight('bold')
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sh.setFrozenRows(1);

  if (numRows > 0) {
    const dataRange = sh.getRange(2, 1, numRows, numCols);
    dataRange.setWrap(true).setVerticalAlignment('top');

    const backgrounds = [];

    for (let r = 0; r < sortedRows.length; r++) {
      const item = sortedRows[r];
      const hasConflict = item.obs && item.obs.length;
      const rowBg = [];

      for (let c = 0; c < numCols; c++) {
        rowBg.push(hasConflict ? '#F4CCCC' : '#FFFFFF');
      }

      backgrounds.push(rowBg);
    }

    dataRange.setBackgrounds(backgrounds);
  }

  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, totalRows, numCols).createFilter();

  sh.autoResizeColumns(1, numCols);
  sh.setColumnWidth(1, 90);
  sh.setColumnWidth(2, 90);
  sh.setColumnWidth(3, 300);
  sh.setColumnWidth(4, 170);
  sh.setColumnWidth(5, 170);
  sh.setColumnWidth(6, 170);
  sh.setColumnWidth(7, 170);
  sh.setColumnWidth(8, 170);
  sh.setColumnWidth(9, 110);
  sh.setColumnWidth(10, 520);
}

function clearOldLabTSheets_(ss) {
  const prefix = REV_CONFIG.LABT_SHEET_PREFIX;
  const sheets = ss.getSheets();

  sheets.forEach(sh => {
    if (sh.getName().startsWith(prefix)) {
      ss.deleteSheet(sh);
    }
  });
}

function compareLabTScheduleRows_(a, b) {
  const minA = minStartInScheduleRow_(a);
  const minB = minStartInScheduleRow_(b);

  if (minA !== minB) return minA - minB;

  const codeCompare = String(a.codigo).localeCompare(String(b.codigo));
  if (codeCompare !== 0) return codeCompare;

  const sectionCompare = String(a.secciones).localeCompare(String(b.secciones), undefined, { numeric: true });
  if (sectionCompare !== 0) return sectionCompare;

  return Number(a.sheetRowNumber) - Number(b.sheetRowNumber);
}

function minStartInScheduleRow_(item) {
  let min = 999999;

  REV_DAYS.forEach((day, idxDay) => {
    const entries = item.dayCells[day.key] || [];
    entries.forEach(txt => {
      const intervals = parseGenericIntervals_(txt);
      intervals.forEach(iv => {
        min = Math.min(min, idxDay * 24 * 60 + iv.start);
      });
    });
  });

  return min === 999999 ? 999999 : min;
}

function buildHourTypeLabel_(typeSet) {
  const labels = [];
  if (typeSet.CLAS) labels.push('CLAS');
  if (typeSet.LABT) labels.push('LABT');
  if (typeSet.AYUD) labels.push('AYUD');
  return labels.join(' + ');
}

function joinDayCell_(arr) {
  if (!arr || !arr.length) return '';
  return arr.join('\n');
}

function parseRutList_(value) {
  const raw = safeStr_(value);
  if (!raw) return [];

  return raw
    .split(/[;,\n]+/)
    .map(x => safeStr_(x))
    .filter(Boolean)
    .map(display => ({ display, rut: normalizeRut_(display) }))
    .filter(x => x.rut);
}

function compareRutText_(a, b) {
  return String(a).localeCompare(String(b), undefined, { numeric: true });
}

function sanitizeSheetName_(name) {
  const cleaned = safeStr_(name)
    .replace(/[\\\/\?\*\[\]:]/g, '-')
    .substring(0, 99)
    .trim();

  return cleaned || 'LABT';
}

function uniqueSheetName_(ss, baseName) {
  let name = baseName.substring(0, 99);
  let counter = 2;

  while (ss.getSheetByName(name)) {
    const suffix = ' ' + counter;
    name = baseName.substring(0, 99 - suffix.length) + suffix;
    counter++;
  }

  return name;
}

/************************************************************
 * SOURCE / HEADERS
 ************************************************************/

function getSourceSheet_(ss) {
  const spreadsheetId = safeStr_(REV_CONFIG.SOURCE_SPREADSHEET_ID);
  const sheetName = safeStr_(REV_CONFIG.SOURCE_SHEET_NAME);

  if (
    !spreadsheetId ||
    spreadsheetId === 'PEGAR_AQUI_EL_ID_DEL_DOCUMENTO'
  ) {
    throw new Error(
      'Debes configurar REV_CONFIG.SOURCE_SPREADSHEET_ID con el ID del documento externo que contiene MAESTRO.'
    );
  }

  if (!sheetName) {
    throw new Error('Debes configurar REV_CONFIG.SOURCE_SHEET_NAME.');
  }

  let sourceSs;

  try {
    sourceSs = SpreadsheetApp.openById(spreadsheetId);
  } catch (error) {
    throw new Error(
      `No se pudo abrir el documento externo con ID ${spreadsheetId}. ` +
      `Verifica que el ID sea correcto y que tu cuenta tenga acceso. Detalle: ${error.message}`
    );
  }

  const sh = sourceSs.getSheetByName(sheetName);

  if (!sh) {
    throw new Error(
      `No se encontró la hoja "${sheetName}" en el documento externo "${sourceSs.getName()}".`
    );
  }

  return sh;
}

function detectHeaderRow_(values, mode) {
  if (REV_CONFIG.HEADER_ROW && REV_CONFIG.HEADER_ROW > 0) {
    return REV_CONFIG.HEADER_ROW - 1;
  }

  const maxRows = Math.min(values.length, 25);

  for (let r = 0; r < maxRows; r++) {
    const rowNorm = values[r].map(normalizeText_);
    const set = new Set(rowNorm);

    let score = 0;

    if (set.has('CURSO MANDANTE')) score += 2;
    if (set.has('CODIGO')) score++;
    if (set.has('TITULO')) score++;
    if (set.has('SECCIONES') || set.has('SECCION') || set.has('SECC.')) score++;
    if (set.has('LUNES')) score++;
    if (set.has('MARTES')) score++;
    if (set.has('MIERCOLES')) score++;
    if (set.has('JUEVES')) score++;
    if (set.has('VIERNES')) score++;

    if (mode === 'PROFES') {
      if (set.has('RUT PROFESOR 1')) score += 2;
      if (score >= 8) return r;
    }

    if (mode === 'HORAS_SALAS') {
      if (set.has('CLASES A PROGRAMAR')) score += 2;
      if (set.has('AYUDANTIAS PROGRAMAR')) score += 2;
      if (set.has('LABORATORIOS O TALLERES PROGRAMAR')) score += 2;
      if (set.has('SALA ESPECIAL CLAS')) score++;
      if (set.has('SALA ESPECIAL AYUD')) score++;
      if (set.has('SALA ESPECIAL LAB')) score++;
      if (score >= 10) return r;
    }

    if (mode === 'EVALUACIONES') {
      if (set.has('EXAMEN (SI O NO)')) score += 2;
      if (set.has('HORARIO EVALUACIONES (19:30 O EN CLASES O EN AYUDANTIAS)')) score += 2;
      if (set.has('CANTIDAD EVALUACIONES (SEMESTRALES)')) score += 2;
      if (score >= 9) return r;
    }

    if (mode === 'LABT') {
      if (set.has('RUT PROFESOR LABT')) score += 3;
      if (set.has('RUT PROFESOR 1')) score += 2;
      if (score >= 9) return r;
    }
  }

  throw new Error(
    'No se pudo detectar la fila de encabezados. Define REV_CONFIG.HEADER_ROW manualmente.'
  );
}

function findHeaderPreferFirst_(headers, candidates) {
  return findHeader_(headers, candidates, 'first');
}

function findHeaderPreferLast_(headers, candidates) {
  return findHeader_(headers, candidates, 'last');
}

function findHeader_(headers, candidates, preference) {
  const exactMatches = [];

  for (const c of candidates) {
    for (let i = 0; i < headers.length; i++) {
      if (safeStr_(headers[i]) === c) exactMatches.push(i);
    }
  }

  if (exactMatches.length) {
    return preference === 'last' ? exactMatches[exactMatches.length - 1] : exactMatches[0];
  }

  const normalizedCandidates = candidates.map(normalizeText_);
  const normMatches = [];

  for (const c of normalizedCandidates) {
    for (let i = 0; i < headers.length; i++) {
      if (normalizeText_(headers[i]) === c) normMatches.push(i);
    }
  }

  if (normMatches.length) {
    return preference === 'last' ? normMatches[normMatches.length - 1] : normMatches[0];
  }

  return -1;
}

function findScheduleDayIndex_(headers, day) {
  // Búsqueda exacta para columnas de horario: Lunes, Martes, Miercoles...
  for (const c of day.scheduleCandidates) {
    for (let i = 0; i < headers.length; i++) {
      if (safeStr_(headers[i]) === c) return i;
    }
  }

  // Fallback: primera aparición normalizada.
  const target = normalizeText_(day.label);
  const matches = [];

  for (let i = 0; i < headers.length; i++) {
    if (normalizeText_(headers[i]) === target) matches.push(i);
  }

  return matches.length ? matches[0] : -1;
}

function findAvailabilityDayIndex_(headers, day) {
  // Búsqueda exacta para disponibilidad: LUNES, MARTES, MIERCOLES...
  for (const c of day.availabilityCandidates) {
    for (let i = 0; i < headers.length; i++) {
      if (safeStr_(headers[i]) === c) return i;
    }
  }

  // Fallback: última aparición normalizada, útil cuando existen Lunes y LUNES.
  const target = normalizeText_(day.label);
  const matches = [];

  for (let i = 0; i < headers.length; i++) {
    if (normalizeText_(headers[i]) === target) matches.push(i);
  }

  return matches.length ? matches[matches.length - 1] : -1;
}

/************************************************************
 * TIEMPO
 ************************************************************/

function timeToMinutes_(value) {
  const s = safeStr_(value);
  const m = s.match(/^(\d{1,2}):(\d{2})$/);

  if (!m) return null;

  const h = Number(m[1]);
  const min = Number(m[2]);

  if (Number.isNaN(h) || Number.isNaN(min)) return null;
  if (h < 0 || h > 23 || min < 0 || min > 59) return null;

  return h * 60 + min;
}

function minutesToTime_(minutes) {
  const h = Math.floor(minutes / 60);
  const m = minutes % 60;

  return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
}

function formatInterval_(start, end) {
  return minutesToTime_(start) + '-' + minutesToTime_(end);
}

function intervalsOverlap_(a, b) {
  return a.start < b.end && b.start < a.end;
}

/************************************************************
 * HELPERS TEXTO
 ************************************************************/

function normalizeText_(value) {
  return safeStr_(value)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
}

function normalizeRut_(value) {
  return safeStr_(value)
    .toUpperCase()
    .replace(/\./g, '')
    .replace(/-/g, '')
    .replace(/\s+/g, '')
    .trim();
}

function normalizeRoom_(value) {
  return normalizeText_(value)
    .replace(/\s+/g, '')
    .replace(/-/g, '-');
}

function isNonExclusiveSpecialRoom_(roomValue) {
  const roomNorm = normalizeText_(roomValue);

  return (REV_CONFIG.NON_EXCLUSIVE_SPECIAL_ROOMS || [])
    .map(normalizeText_)
    .includes(roomNorm);
}

function safeStr_(value) {
  return value == null ? '' : String(value).trim();
}

function buildCourseKey_(codigo, secciones) {
  return normalizeText_(codigo) + '||' + normalizeText_(secciones);
}

function addUniqueObs_(info, msg) {
  if (!info) return;
  if (!info.obs.includes(msg)) info.obs.push(msg);
}

function isYes_(value) {
  const t = normalizeText_(value);
  return t === 'SI' || t === 'SÍ' || t === 'YES' || t === 'Y';
}

/************************************************************
 * ANALISIS 5: TOPES ENTRE CURSOS DEL MISMO SEMESTRE
 *
 * Revisa conflictos para cohortes definidas por:
 * Plan Común, ICI, IOC, ICE, ICC, ICA, ICQ.
 * El valor puede ser 7, 5hi, 10f, 10f, 10g, etc.; se usa el/los
 * números de semestre presentes en la celda.
 ************************************************************/

function revisarTopesMismoSemestre() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const range = sh.getDataRange();
  const display = range.getDisplayValues();
  const raw = range.getValues();

  if (!display || display.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(display, 'EVALUACIONES');
  const headers = display[headerRowIdx];
  const dataRows = display.slice(headerRowIdx + 1);
  const rawRows = raw.slice(headerRowIdx + 1);

  const idx = buildIndexesMismoSemestre_(headers);
  validateIndexesMismoSemestre_(idx);

  const dateCols = findEvaluationDateColumns_(headers, idx.scheduleDays);
  const events = [];

  dataRows.forEach((row, localIdx) => {
    const rawRow = rawRows[localIdx];
    const cursoMandante = normalizeText_(row[idx.cursoMandante]);
    if (cursoMandante !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const titulo = safeStr_(row[idx.titulo]);
    const secciones = safeStr_(row[idx.secciones]);
    if (!codigo && !titulo && !secciones) return;

    const courseKey = buildCourseKey_(codigo, secciones);
    const listaCruzada = idx.listaCruzada >= 0 ? safeStr_(row[idx.listaCruzada]) : '';
    const semesterTags = parseSemesterTagsForRow_(row, idx.semesterCols);
    if (!semesterTags.length) return;

    REV_DAYS.forEach(day => {
      const schedText = safeStr_(row[idx.scheduleDays[day.key]]);
      if (!schedText) return;
      const parsed = parseTypedIntervals_(schedText, ['CLAS', 'AYUD', 'LABT']);
      parsed.forEach(ev => {
        events.push({
          codigo, titulo, secciones, courseKey, listaCruzada,
          type: ev.type,
          typeLabel: typeLabel_(ev.type),
          dayKey: day.key,
          dayLabel: day.label,
          dateKey: '',
          dateLabel: '',
          isDated: false,
          start: ev.start,
          end: ev.end,
          intervalLabel: formatInterval_(ev.start, ev.end),
          semesterTags
        });
      });
    });

    dateCols.forEach(colInfo => {
      const cellText = safeStr_(row[colInfo.index]);
      if (!cellText) return;
      const parsed = parseTypedIntervals_(cellText, ['CLAS', 'AYUD', 'LABT', 'TARDE', 'EXAM']);
      parsed.forEach(ev => {
        const dayInfo = colInfo.dayKey ? colInfo : headerToDayInfo_(colInfo.header);
        events.push({
          codigo, titulo, secciones, courseKey, listaCruzada,
          type: ev.type,
          typeLabel: typeLabel_(ev.type),
          dayKey: dayInfo ? dayInfo.dayKey || dayInfo.key : '',
          dayLabel: dayInfo ? dayInfo.dayLabel || dayInfo.label : '',
          dateKey: makeSemesterDateKeyFromHeader_(raw[headerRowIdx][colInfo.index], colInfo.header),
          dateLabel: colInfo.header,
          isDated: true,
          start: ev.start,
          end: ev.end,
          intervalLabel: formatInterval_(ev.start, ev.end),
          semesterTags
        });
      });
    });
  });

  const rows = buildSameSemesterConflictRows_(events);
  writeSameSemesterOutput_(ss, rows);
}

function buildIndexesMismoSemestre_(headers) {
  const scheduleDays = {};
  REV_DAYS.forEach(day => {
    scheduleDays[day.key] = findScheduleDayIndex_(headers, day);
  });

  return {
    cursoMandante: findHeaderPreferFirst_(headers, ['CURSO MANDANTE']),
    codigo: findHeaderPreferFirst_(headers, ['CODIGO']),
    titulo: findHeaderPreferFirst_(headers, ['TITULO', 'TÍTULO']),
    secciones: findHeaderPreferFirst_(headers, ['SECCIONES', 'SECCION', 'SECCIÓN', 'SECC.']),
    listaCruzada: findHeaderPreferFirst_(headers, ['LISTA CRUZADA']),
    scheduleDays,
    semesterCols: [
      { major: 'PLAN COMÚN', index: findHeaderPreferFirst_(headers, ['Plan Común', 'Plan Comun', 'PLAN COMÚN', 'PLAN COMUN']) },
      { major: 'ICI', index: findHeaderPreferFirst_(headers, ['ICI']) },
      { major: 'IOC', index: findHeaderPreferFirst_(headers, ['IOC']) },
      { major: 'ICE', index: findHeaderPreferFirst_(headers, ['ICE']) },
      { major: 'ICC', index: findHeaderPreferFirst_(headers, ['ICC']) },
      { major: 'ICA', index: findHeaderPreferFirst_(headers, ['ICA']) },
      { major: 'ICQ', index: findHeaderPreferFirst_(headers, ['ICQ']) }
    ]
  };
}

function validateIndexesMismoSemestre_(idx) {
  const missing = [];
  if (idx.cursoMandante < 0) missing.push('CURSO MANDANTE');
  if (idx.codigo < 0) missing.push('CODIGO');
  if (idx.titulo < 0) missing.push('TITULO');
  if (idx.secciones < 0) missing.push('SECCIONES');
  REV_DAYS.forEach(day => {
    if (idx.scheduleDays[day.key] < 0) missing.push(day.label);
  });
  idx.semesterCols.forEach(col => {
    if (col.index < 0) missing.push(col.major);
  });
  if (missing.length) {
    throw new Error('No se encontraron columnas obligatorias para topes de mismo semestre: ' + missing.join(', '));
  }
}

function parseSemesterTagsForRow_(row, semesterCols) {
  const out = [];
  const seen = new Set();
  semesterCols.forEach(col => {
    if (col.index < 0) return;
    const semesters = extractSemesterNumbers_(row[col.index]);
    semesters.forEach(sem => {
      const key = col.major + '||' + sem;
      if (seen.has(key)) return;
      seen.add(key);
      out.push({ major: col.major, semester: sem });
    });
  });
  return out;
}

function extractSemesterNumbers_(value) {
  const s = safeStr_(value);
  if (!s) return [];
  const matches = s.match(/\d{1,2}/g) || [];
  const seen = new Set();
  const out = [];
  matches.forEach(x => {
    const n = Number(x);
    if (!Number.isFinite(n) || n < 1 || n > 12) return;
    if (seen.has(n)) return;
    seen.add(n);
    out.push(n);
  });
  return out;
}

function buildSameSemesterConflictRows_(events) {
  const rows = [];
  const byCohort = {};

  events.forEach(ev => {
    ev.semesterTags.forEach(tag => {
      const key = tag.major + '||' + tag.semester;
      if (!byCohort[key]) byCohort[key] = [];
      byCohort[key].push({ event: ev, tag });
    });
  });

  const seenConflicts = new Set();

  Object.keys(byCohort).forEach(cohortKey => {
    const arr = byCohort[cohortKey];
    for (let i = 0; i < arr.length; i++) {
      for (let j = i + 1; j < arr.length; j++) {
        const a = arr[i].event;
        const b = arr[j].event;
        if (a.courseKey === b.courseKey) continue;
        if (sameNonEmptyCode_(a.codigo, b.codigo)) continue;
        if (sameNonEmptyCrossList_(a.listaCruzada, b.listaCruzada)) continue;

        const conflict = sameSemesterConflictDetail_(a, b);
        if (!conflict.hasConflict) continue;

        const tag = arr[i].tag;
        const unique = [
          tag.major, tag.semester,
          a.courseKey, b.courseKey,
          a.type, b.type,
          a.dateKey || a.dayKey, b.dateKey || b.dayKey,
          conflict.label
        ].sort().join('||');
        if (seenConflicts.has(unique)) continue;
        seenConflicts.add(unique);

        rows.push([
          'ERROR',
          tag.major,
          tag.semester,
          a.codigo,
          a.secciones,
          a.titulo,
          a.typeLabel,
          eventWhenLabel_(a),
          a.intervalLabel,
          b.codigo,
          b.secciones,
          b.titulo,
          b.typeLabel,
          eventWhenLabel_(b),
          b.intervalLabel,
          conflict.obs.replace('{major}', tag.major).replace('{semester}', tag.semester)
        ]);
      }
    }
  });

  if (!rows.length) {
    rows.push(['OK', '', '', '', '', '', '', '', '', '', '', '', '', '', '', 'No se detectaron topes entre cursos del mismo semestre.']);
  }

  return rows;
}

function sameSemesterConflictDetail_(a, b) {
  if (a.start == null || a.end == null || b.start == null || b.end == null) {
    return { hasConflict: false, label: '', obs: '' };
  }

  // Regla corregida:
  // 1) Evaluaciones fechadas se comparan SOLO contra otras evaluaciones fechadas.
  //    Para que haya conflicto deben coincidir en fecha y solaparse en horario.
  //    Esto evita falsos positivos como EXAM vs AYUD semanal, porque el periodo de
  //    examen ocurre fuera del periodo normal de clases.
  // 2) Horarios semanales CLAS/AYUD/LAB/TALLER se comparan SOLO contra otros
  //    horarios semanales, exigiendo mismo día y solapamiento horario.
  // 3) No se compara evaluación fechada contra horario semanal.

  if (a.isDated || b.isDated) {
    if (!(a.isDated && b.isDated)) {
      return { hasConflict: false, label: '', obs: '' };
    }

    const sameDate = !!a.dateKey && !!b.dateKey && a.dateKey === b.dateKey;
    if (!sameDate) return { hasConflict: false, label: '', obs: '' };
    if (!intervalsOverlap_(a, b)) return { hasConflict: false, label: '', obs: '' };

    const overlap = formatInterval_(Math.max(a.start, b.start), Math.min(a.end, b.end));
    const sameDayLabel = a.dateLabel || b.dateLabel || 'misma fecha';
    return {
      hasConflict: true,
      label: 'EVAL_' + a.dateKey + '_' + overlap,
      obs: `Evaluaciones de cursos del mismo semestre ({major} semestre {semester}) se superponen el ${sameDayLabel} en ${overlap}.`
    };
  }

  if (!(!!a.dayKey && !!b.dayKey && a.dayKey === b.dayKey)) {
    return { hasConflict: false, label: '', obs: '' };
  }

  if (!intervalsOverlap_(a, b)) return { hasConflict: false, label: '', obs: '' };

  const overlap = formatInterval_(Math.max(a.start, b.start), Math.min(a.end, b.end));
  return {
    hasConflict: true,
    label: overlap,
    obs: `Tope de cursos del mismo semestre ({major} semestre {semester}) en ${overlap}.`
  };
}

function sameSemesterEventsOverlap_(a, b) {
  return sameSemesterConflictDetail_(a, b).hasConflict;
}

function eventWhenLabel_(ev) {
  if (ev.isDated) return ev.dateLabel || ev.dayLabel || 'fecha no reconocida';
  return ev.dayLabel || 'día no reconocido';
}

function sameNonEmptyCode_(a, b) {
  return normalizeText_(a) && normalizeText_(a) === normalizeText_(b);
}

function sameNonEmptyCrossList_(a, b) {
  return normalizeText_(a) && normalizeText_(a) === normalizeText_(b);
}

function makeSemesterDateKeyFromHeader_(raw, display) {
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    return Utilities.formatDate(raw, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const parsed = parseDateFromHeader_(display);
  if (parsed) {
    return Utilities.formatDate(parsed, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return normalizeText_(display);
}

function writeSameSemesterOutput_(ss, rows) {
  let out = ss.getSheetByName(REV_CONFIG.OUTPUT_MISMO_SEMESTRE);
  if (!out) out = ss.insertSheet(REV_CONFIG.OUTPUT_MISMO_SEMESTRE);
  else out.clear();

  const header = [
    'ESTADO', 'CARRERA', 'SEMESTRE',
    'CODIGO A', 'SECCIONES A', 'TITULO A', 'TIPO A', 'DIA/FECHA A', 'HORA A',
    'CODIGO B', 'SECCIONES B', 'TITULO B', 'TIPO B', 'DIA/FECHA B', 'HORA B',
    'OBS'
  ];

  out.getRange(1, 1, 1, header.length).setValues([header]);
  if (rows.length) out.getRange(2, 1, rows.length, header.length).setValues(rows);
  formatOutput_(out, rows.length, header.length, 16);
}
