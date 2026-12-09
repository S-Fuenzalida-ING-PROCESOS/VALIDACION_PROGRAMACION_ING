/************************************************************
 * ANALISIS 6: TOPES ENTRE SEMESTRES
 *
 * Pregunta al usuario un par de semestres (cohortes) y revisa topes
 * de horario semanal (CLAS / AYUD / LAB-TALLER en columnas Lunes..Viernes)
 * entre las asignaturas de una cohorte y las de la otra.
 *
 * Cohorte = carrera + semestre, según columnas:
 *   Plan Común, ICI, IOC, ICE, ICC, ICA, ICQ
 *
 * Formatos aceptados en el cuadro de diálogo:
 *   1-2            → semestres 1 y 2 en modo "todas": compara cada columna
 *                    consigo misma (PC1 vs PC2, ICI1 vs ICI2, ...) y además
 *                    Plan Común contra cada carrera (PC1 vs ICI2, ICI1 vs PC2, ...).
 *                    Nunca cruza dos carreras distintas (ej. ICI vs ICQ).
 *   ICI 4-5        → solo Industrial, semestres 4 y 5.
 *   PC 4-ICI 5     → Plan Común semestre 4 contra Industrial semestre 5.
 *   Separadores válidos: "-", ",", ";", "/", " y ", " vs ".
 *
 * Reglas:
 * - Solo filas con CURSO MANDANTE = "SI".
 * - No se considera tope entre filas del mismo CODIGO (secciones de un
 *   mismo curso), mismo CODIGO+SECCIONES ni misma LISTA CRUZADA.
 * - Se reportan TODAS las asignaturas del par, con OK o el detalle de topes.
 *
 * Output: una hoja por par consultado, ej. "TOPES SEM PC4 vs ICI5".
 * Se reutiliza (se limpia) si ya existe.
 *
 * Requiere el script maestro (usa sus helpers: getSourceSheet_,
 * detectHeaderRow_, buildIndexesMismoSemestre_, parseSemesterTagsForRow_,
 * parseTypedIntervals_, formatOutput_, etc.).
 ************************************************************/

const ENTRE_SEM_CONFIG = {
  OUTPUT_PREFIX: 'TOPES SEM ',
  MAJORS: [
    { key: 'PLAN COMÚN', short: 'PC', label: 'Plan Común', aliases: ['PC', 'PLAN COMUN', 'PLANCOMUN', 'COMUN', 'PLAN'] },
    { key: 'ICI', short: 'ICI', label: 'ICI', aliases: ['ICI'] },
    { key: 'IOC', short: 'IOC', label: 'IOC', aliases: ['IOC'] },
    { key: 'ICE', short: 'ICE', label: 'ICE', aliases: ['ICE'] },
    { key: 'ICC', short: 'ICC', label: 'ICC', aliases: ['ICC'] },
    { key: 'ICA', short: 'ICA', label: 'ICA', aliases: ['ICA'] },
    { key: 'ICQ', short: 'ICQ', label: 'ICQ', aliases: ['ICQ'] }
  ]
};

function revisarTopesEntreSemestres() {
  const ui = SpreadsheetApp.getUi();

  const resp = ui.prompt(
    'Topes entre semestres',
    'Indica el par de semestres a comparar. Ejemplos:\n\n' +
    '   1-2           → semestres 1 y 2 (Plan Común y cada carrera)\n' +
    '   ICI 4-5       → solo Industrial, semestres 4 y 5\n' +
    '   PC 4-ICI 5    → Plan Común 4 contra Industrial 5\n\n' +
    'Carreras válidas: PC, ICI, IOC, ICE, ICC, ICA, ICQ.',
    ui.ButtonSet.OK_CANCEL
  );

  if (resp.getSelectedButton() !== ui.Button.OK) return;

  let request;
  try {
    request = parseSemesterPairInput_(resp.getResponseText());
  } catch (e) {
    ui.alert('Entrada no válida', e.message, ui.ButtonSet.OK);
    return;
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const values = sh.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(values, 'EVALUACIONES');
  const headers = values[headerRowIdx];
  const dataRows = values.slice(headerRowIdx + 1);

  // Mismas columnas que la revisión de mismo semestre.
  const idx = buildIndexesMismoSemestre_(headers);
  validateIndexesMismoSemestre_(idx);

  // 1) Leer cursos con sus cohortes y eventos semanales.
  const coursesByCohort = {};

  dataRows.forEach((row, localIdx) => {
    const sheetRowNumber = headerRowIdx + 2 + localIdx;

    if (normalizeText_(row[idx.cursoMandante]) !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const titulo = safeStr_(row[idx.titulo]);
    const secciones = safeStr_(row[idx.secciones]);
    if (!codigo && !titulo && !secciones) return;

    const tags = parseSemesterTagsForRow_(row, idx.semesterCols);
    if (!tags.length) return;

    const course = {
      rowKey: String(sheetRowNumber),
      sheetRowNumber,
      codigo,
      titulo,
      secciones,
      courseKey: buildCourseKey_(codigo, secciones),
      listaCruzada: idx.listaCruzada >= 0 ? safeStr_(row[idx.listaCruzada]) : '',
      events: [],
      scheduleByDay: {},
      obs: []
    };

    REV_DAYS.forEach(day => {
      const schedText = safeStr_(row[idx.scheduleDays[day.key]]);
      const parsed = parseTypedIntervals_(schedText, ['CLAS', 'AYUD', 'LABT']);
      parsed.forEach(ev => {
        course.events.push({
          dayKey: day.key,
          dayLabel: day.label,
          type: ev.type,
          typeLabel: ev.typeLabel,
          start: ev.start,
          end: ev.end
        });
      });
      if (parsed.length) {
        course.scheduleByDay[day.key] =
          day.label + ': ' + parsed.map(ev => `${ev.typeLabel} ${ev.intervalLabel}`).join(', ');
      }
    });

    tags.forEach(tag => {
      const key = cohortKey_(tag.major, tag.semester);
      if (!coursesByCohort[key]) coursesByCohort[key] = [];
      coursesByCohort[key].push(course);
    });
  });

  // 2) Comparar cada par de cohortes.
  const involved = {};           // rowKey -> { course, cohorts: [] , order }
  const checkedPairs = new Set(); // evita revisar dos veces el mismo par de filas
  let orderCounter = 0;

  const markInvolved = (course, cohort) => {
    if (!involved[course.rowKey]) {
      involved[course.rowKey] = { course, cohorts: [], order: orderCounter++ };
    }
    const label = cohortLabel_(cohort);
    if (!involved[course.rowKey].cohorts.includes(label)) {
      involved[course.rowKey].cohorts.push(label);
    }
  };

  request.pairs.forEach(pair => {
    const ca = pair[0];
    const cb = pair[1];
    const listA = coursesByCohort[cohortKey_(ca.major, ca.semester)] || [];
    const listB = coursesByCohort[cohortKey_(cb.major, cb.semester)] || [];

    listA.forEach(c => markInvolved(c, ca));
    listB.forEach(c => markInvolved(c, cb));

    listA.forEach(x => {
      listB.forEach(y => {
        if (x.rowKey === y.rowKey) return;
        if (x.courseKey === y.courseKey) return;
        if (sameNonEmptyCode_(x.codigo, y.codigo)) return;
        if (sameNonEmptyCrossList_(x.listaCruzada, y.listaCruzada)) return;

        const pairKey = [x.rowKey, y.rowKey].sort().join('||') + '||' +
          [cohortKey_(ca.major, ca.semester), cohortKey_(cb.major, cb.semester)].sort().join('||');
        if (checkedPairs.has(pairKey)) return;
        checkedPairs.add(pairKey);

        x.events.forEach(ea => {
          y.events.forEach(eb => {
            if (ea.dayKey !== eb.dayKey) return;
            if (!intervalsOverlap_(ea, eb)) return;

            const overlap = formatInterval_(Math.max(ea.start, eb.start), Math.min(ea.end, eb.end));

            addUniqueObs_(x,
              `Tope con ${cohortLabel_(cb)} el ${ea.dayLabel} ${overlap}: ` +
              `${y.codigo} sec. ${y.secciones || '(sin sección)'} - ${y.titulo} ` +
              `(${ea.typeLabel} vs ${eb.typeLabel}).`
            );
            addUniqueObs_(y,
              `Tope con ${cohortLabel_(ca)} el ${eb.dayLabel} ${overlap}: ` +
              `${x.codigo} sec. ${x.secciones || '(sin sección)'} - ${x.titulo} ` +
              `(${eb.typeLabel} vs ${ea.typeLabel}).`
            );
          });
        });
      });
    });
  });

  // 3) Armar filas de salida: todas las asignaturas del par.
  const items = Object.keys(involved).map(k => involved[k]);

  items.forEach(item => {
    if (!item.course.events.length) {
      addUniqueObs_(item.course,
        'Sin horario semanal programado (Lunes a Viernes); no se pudieron revisar topes.'
      );
    }
  });

  items.sort((a, b) => {
    const cohortCompare = a.cohorts[0].localeCompare(b.cohorts[0], undefined, { numeric: true });
    if (cohortCompare !== 0) return cohortCompare;
    const codeCompare = String(a.course.codigo).localeCompare(String(b.course.codigo));
    if (codeCompare !== 0) return codeCompare;
    return String(a.course.secciones).localeCompare(String(b.course.secciones), undefined, { numeric: true });
  });

  const rows = items.map(item => {
    const c = item.course;
    const horario = REV_DAYS
      .map(day => c.scheduleByDay[day.key])
      .filter(Boolean)
      .join('\n');

    return [
      item.cohorts.join('; '),
      c.codigo,
      c.secciones,
      c.titulo,
      horario,
      c.obs.length ? c.obs.join('\n') : 'OK'
    ];
  });

  const out = writeEntreSemestresOutput_(ss, request, rows);

  const withConflicts = rows.filter(r => r[5] !== 'OK').length;
  ss.setActiveSheet(out);

  if (!rows.length) {
    ui.alert(
      'Topes entre semestres',
      `No se encontraron asignaturas con CURSO MANDANTE = SI para ${request.title}.`,
      ui.ButtonSet.OK
    );
  } else {
    ss.toast(
      `${rows.length} asignatura(s) revisadas; ${withConflicts} con observaciones.`,
      `Topes ${request.title}`,
      8
    );
  }
}

/************************************************************
 * ENTRADA DEL USUARIO
 ************************************************************/

function parseSemesterPairInput_(text) {
  const norm = normalizeText_(text)
    .replace(/\s+VS\.?\s+/g, '-')
    .replace(/\s+Y\s+/g, '-')
    .replace(/[,;\/–—]/g, '-');

  const parts = norm.split('-').map(s => s.trim()).filter(Boolean);

  if (parts.length !== 2) {
    throw new Error(
      `No se reconoció "${text}". Debes indicar exactamente dos semestres, por ejemplo: 1-2, ICI 4-5 o PC 4-ICI 5.`
    );
  }

  const a = parseCohortToken_(parts[0]);
  const b = parseCohortToken_(parts[1]);

  // Si solo un lado trae carrera, el otro la hereda (ej. "ICI 4-5").
  if (a.major && !b.major) b.major = a.major;
  if (b.major && !a.major) a.major = b.major;

  // Modo "todas": ningún lado indica carrera.
  if (!a.major && !b.major) {
    if (a.semester === b.semester) {
      throw new Error('Los dos semestres son iguales. Para eso usa "Revisar topes mismo semestre".');
    }

    const pc = ENTRE_SEM_CONFIG.MAJORS[0].key;
    const pairs = [];

    ENTRE_SEM_CONFIG.MAJORS.forEach(m => {
      pairs.push([
        { major: m.key, semester: a.semester },
        { major: m.key, semester: b.semester }
      ]);
    });

    ENTRE_SEM_CONFIG.MAJORS.slice(1).forEach(m => {
      pairs.push([
        { major: pc, semester: a.semester },
        { major: m.key, semester: b.semester }
      ]);
      pairs.push([
        { major: m.key, semester: a.semester },
        { major: pc, semester: b.semester }
      ]);
    });

    return {
      title: `Semestres ${a.semester} y ${b.semester} (todas)`,
      sheetSuffix: `${a.semester} vs ${b.semester}`,
      pairs
    };
  }

  if (a.major === b.major && a.semester === b.semester) {
    throw new Error('Las dos cohortes son iguales. Para eso usa "Revisar topes mismo semestre".');
  }

  return {
    title: `${cohortLabel_(a)} y ${cohortLabel_(b)}`,
    sheetSuffix: `${cohortShort_(a)} vs ${cohortShort_(b)}`,
    pairs: [[a, b]]
  };
}

function parseCohortToken_(token) {
  const t = safeStr_(token);
  const m = t.match(/^([A-Z ]*?)\s*(\d{1,2})$/);

  if (!m) {
    throw new Error(`No se reconoció "${t}". Usa el formato CARRERA SEMESTRE (ej. ICI 5) o solo el número.`);
  }

  const semester = Number(m[2]);
  if (semester < 1 || semester > 12) {
    throw new Error(`Semestre fuera de rango en "${t}" (debe ser entre 1 y 12).`);
  }

  const alias = safeStr_(m[1]).replace(/\s+/g, ' ');
  let major = '';

  if (alias) {
    const found = ENTRE_SEM_CONFIG.MAJORS.find(mj =>
      mj.aliases.some(al => normalizeText_(al) === alias || normalizeText_(al).replace(/\s+/g, '') === alias.replace(/\s+/g, ''))
    );
    if (!found) {
      throw new Error(`Carrera "${alias}" no reconocida. Usa PC, ICI, IOC, ICE, ICC, ICA o ICQ.`);
    }
    major = found.key;
  }

  return { major, semester };
}

/************************************************************
 * HELPERS COHORTE
 ************************************************************/

function cohortKey_(major, semester) {
  return major + '||' + semester;
}

function cohortMajorInfo_(majorKey) {
  return ENTRE_SEM_CONFIG.MAJORS.find(m => m.key === majorKey) || { short: majorKey, label: majorKey };
}

function cohortLabel_(cohort) {
  return `${cohortMajorInfo_(cohort.major).label} ${cohort.semester}`;
}

function cohortShort_(cohort) {
  return `${cohortMajorInfo_(cohort.major).short}${cohort.semester}`;
}

/************************************************************
 * OUTPUT
 ************************************************************/

function writeEntreSemestresOutput_(ss, request, rows) {
  const sheetName = sanitizeSheetName_(ENTRE_SEM_CONFIG.OUTPUT_PREFIX + request.sheetSuffix);

  let out = ss.getSheetByName(sheetName);
  if (!out) out = ss.insertSheet(sheetName);
  else out.clear();

  const header = [
    'COHORTE',
    'CODIGO',
    'SECCIONES',
    'TITULO',
    'HORARIO SEMANAL',
    'OBS'
  ];

  out.getRange(1, 1, 1, header.length).setValues([header]);

  if (rows.length) {
    out.getRange(2, 1, rows.length, header.length).setValues(rows);
  }

  formatOutput_(out, rows.length, header.length, 6);

  // Ajustes de ancho específicos de esta hoja.
  out.setColumnWidth(2, 100);
  out.setColumnWidth(4, 300);
  out.setColumnWidth(5, 260);
  out.setColumnWidth(6, 650);

  return out;
}
