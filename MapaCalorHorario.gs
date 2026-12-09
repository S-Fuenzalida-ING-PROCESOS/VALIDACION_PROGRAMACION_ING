/************************************************************
 * ANALISIS 8: MAPA DE CALOR DE DEMANDA HORARIA
 *
 * Submenú "Mapa de Calor Horario" dentro de "Revisiones Horario".
 *
 * Cuenta, para cada día (Lunes..Viernes) y banda horaria
 * (08:30-09:20, 09:30-10:20, 10:30-11:20, ... hasta 18:30-19:20;
 * los bloques de 19:30 en adelante no se consideran), cuántas actividades
 * semanales programadas la ocupan. Una actividad ocupa una banda si
 * su horario se superpone con ella (CLAS 10:30-13:20 ocupa 3 bandas).
 *
 * Opciones del menú:
 * 1) Mapa de calor general → hoja MAPA CALOR HORARIO, con bloques:
 *      - Todas las actividades (CLAS + AYUD + LAB/TALLER)
 *      - CLAS
 *      - AYUD
 *      - LAB/TALLER
 *      - Cupos en sala (suma de cupos de las secciones en la banda)
 * 2) Mapa de calor por sala especial → hoja MAPA CALOR SALAS ESP,
 *    un bloque por cada sala especial solicitada en CLAS/AYUD/LAB.
 * 3) Mapa de calor salas de computación → hoja MAPA CALOR SALAS COMP,
 *    un bloque con todas las salas de computación (COMPUTER_ROOMS) y
 *    uno por cada sala. Son salas únicas: más de 1 en una celda es tope.
 *
 * Cada celda trae una nota con el nombre y sección de las asignaturas
 * que la ocupan. En el mapa general, la nota parte indicando qué salas
 * de computación se demandan en ese bloque.
 *
 * Reglas:
 * - Solo filas con CURSO MANDANTE = "SI" (una liga = una sala).
 * - Cupos: si la fila tiene LC / LISTA CRUZADA, se suman los cupos
 *   de todas las filas con la misma LC y sección.
 *
 * Requiere el script maestro (Código.gs): getSourceSheet_,
 * detectHeaderRow_, buildWeeklyScheduleByDayType_, normalizeRoom_,
 * findHeaderPreferFirst_, etc.
 ************************************************************/

const MAPA_CALOR_CONFIG = {
  OUTPUT_GENERAL: 'MAPA CALOR HORARIO',
  OUTPUT_SALAS: 'MAPA CALOR SALAS ESP',
  OUTPUT_COMP: 'MAPA CALOR SALAS COMP',

  // Bandas horarias (módulos de 50 minutos).
  BANDS: [
    { start: '08:30', end: '09:20' },
    { start: '09:30', end: '10:20' },
    { start: '10:30', end: '11:20' },
    { start: '11:30', end: '12:20' },
    { start: '12:30', end: '13:20' },
    { start: '13:30', end: '14:20' },
    { start: '14:30', end: '15:20' },
    { start: '15:30', end: '16:20' },
    { start: '16:30', end: '17:20' },
    { start: '17:30', end: '18:20' },
    { start: '18:30', end: '19:20' }
  ],

  // Salas de computación (se agrupan por nombre normalizado).
  COMPUTER_ROOMS: ['L.COMP-01', 'L.COMP-02', 'COMP-01', 'COMP-02'],

  TYPES: ['CLAS', 'AYUD', 'LABT'],

  // Actividades que parten a esta hora o después no se consideran.
  CUTOFF_START: '19:30',

  // Colores del degradado: mínimo → medio → máximo.
  COLOR_MIN: '#FFFFFF',
  COLOR_MID: '#FFD666',
  COLOR_MAX: '#E06666',

  // Máximo de secciones listadas en la nota de cada celda.
  MAX_NOTE_ITEMS: 60
};

/************************************************************
 * MENÚ
 ************************************************************/

// Submenú que se agrega dentro de "Revisiones Horario" (ver onOpen en Código.gs).
function crearSubmenuMapaCalorHorario_(ui) {
  return ui.createMenu('Mapa de Calor Horario')
    .addItem('Generar mapa de calor general', 'generarMapaCalorHorario')
    .addItem('Generar mapa de calor por sala especial', 'generarMapaCalorSalasEspeciales')
    .addItem('Generar mapa de calor salas de computación', 'generarMapaCalorSalasComputacion');
}

/************************************************************
 * MAPA GENERAL
 ************************************************************/

function generarMapaCalorHorario() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = leerActividadesSemanalesMapa_();

  const blocks = [
    {
      title: 'Todas las actividades (CLAS + AYUD + LAB/TALLER): n° de secciones en sala',
      filter: () => true,
      weight: () => 1
    },
    { title: 'CLAS: n° de secciones en sala', filter: a => a.type === 'CLAS', weight: () => 1 },
    { title: 'AYUD: n° de secciones en sala', filter: a => a.type === 'AYUD', weight: () => 1 },
    { title: 'LAB/TALLER: n° de secciones en sala', filter: a => a.type === 'LABT', weight: () => 1 },
    {
      title: 'Cupos en sala (suma de cupos de las secciones, todas las actividades)',
      filter: () => true,
      weight: a => a.cupos
    }
  ];

  const out = getOrResetMapaSheet_(ss, MAPA_CALOR_CONFIG.OUTPUT_GENERAL);
  writeMapaHeader_(out, 'Mapa de calor de demanda horaria semanal', data);

  let row = 4;
  blocks.forEach(b => {
    const acts = data.activities.filter(b.filter);
    const matrix = buildHeatmapMatrix_(acts, b.weight, { showComputerRooms: true });
    row = writeHeatmapBlock_(out, row, b.title, matrix) + 2;
  });

  formatMapaSheet_(out);
  ss.setActiveSheet(out);
}

/************************************************************
 * MAPA SALAS DE COMPUTACIÓN
 ************************************************************/

function generarMapaCalorSalasComputacion() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = leerActividadesSemanalesMapa_();

  const compKeys = MAPA_CALOR_CONFIG.COMPUTER_ROOMS.map(normalizeRoom_);
  const compActs = data.activities.filter(a => a.roomKey && compKeys.includes(a.roomKey));

  const out = getOrResetMapaSheet_(ss, MAPA_CALOR_CONFIG.OUTPUT_COMP);
  writeMapaHeader_(out, 'Mapa de calor de salas de computación (CLAS + AYUD + LAB/TALLER)', data);
  out.getRange(3, 1).setValue(
    'Cada sala de computación es única: un valor mayor a 1 en su bloque indica un tope de sala.'
  ).setFontColor('#990000');

  let row = 5;
  const totalHours = compActs.reduce((s, a) => s + countAcademicBlocks_(a.start, a.end), 0);
  row = writeHeatmapBlock_(
    out, row,
    `Todas las salas de computación (${MAPA_CALOR_CONFIG.COMPUTER_ROOMS.join(', ')}): n° de salas ocupadas (${totalHours} h/sem)`,
    buildHeatmapMatrix_(compActs, () => 1, { showRoomOnEveryLine: true })
  ) + 2;

  MAPA_CALOR_CONFIG.COMPUTER_ROOMS.forEach(roomName => {
    const key = normalizeRoom_(roomName);
    const acts = compActs.filter(a => a.roomKey === key);
    const hours = acts.reduce((s, a) => s + countAcademicBlocks_(a.start, a.end), 0);
    row = writeHeatmapBlock_(
      out, row,
      `${roomName}: n° de secciones en sala (${hours} h/sem)`,
      buildHeatmapMatrix_(acts, () => 1)
    ) + 2;
  });

  formatMapaSheet_(out);
  ss.setActiveSheet(out);
}

/************************************************************
 * MAPA POR SALA ESPECIAL
 ************************************************************/

function generarMapaCalorSalasEspeciales() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = leerActividadesSemanalesMapa_();

  const withRoom = data.activities.filter(a => a.roomKey);
  if (!withRoom.length) {
    SpreadsheetApp.getUi().alert('No hay actividades semanales con sala especial en filas mandantes.');
    return;
  }

  // Agrupa por sala; nombre visible = variante más usada.
  const byRoom = {};
  withRoom.forEach(a => {
    if (!byRoom[a.roomKey]) byRoom[a.roomKey] = { acts: [], labels: {} };
    byRoom[a.roomKey].acts.push(a);
    byRoom[a.roomKey].labels[a.room] = (byRoom[a.roomKey].labels[a.room] || 0) + 1;
  });

  const rooms = Object.keys(byRoom).map(k => {
    const g = byRoom[k];
    const label = Object.keys(g.labels).sort((a, b) => g.labels[b] - g.labels[a])[0];
    const hours = g.acts.reduce((s, a) => s + countAcademicBlocks_(a.start, a.end), 0);
    return { key: k, label, acts: g.acts, hours };
  }).sort((a, b) => b.hours - a.hours || a.label.localeCompare(b.label));

  const out = getOrResetMapaSheet_(ss, MAPA_CALOR_CONFIG.OUTPUT_SALAS);
  writeMapaHeader_(out, 'Mapa de calor por sala especial (CLAS + AYUD + LAB/TALLER)', data);

  let row = 4;
  rooms.forEach(r => {
    const title = `${r.label}: n° de secciones en sala (${r.hours} h/sem)`;
    row = writeHeatmapBlock_(out, row, title, buildHeatmapMatrix_(r.acts, () => 1)) + 2;
  });

  formatMapaSheet_(out);
  ss.setActiveSheet(out);
}

/************************************************************
 * LECTURA
 ************************************************************/

function leerActividadesSemanalesMapa_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = getSourceSheet_(ss);
  const values = sh.getDataRange().getDisplayValues();

  if (!values || values.length < 2) {
    throw new Error('La hoja fuente no tiene datos suficientes.');
  }

  const headerRowIdx = detectHeaderRow_(values, 'HORAS_SALAS');
  const headers = values[headerRowIdx];
  const dataRows = values.slice(headerRowIdx + 1);

  const scheduleDays = {};
  REV_DAYS.forEach(day => {
    scheduleDays[day.key] = findScheduleDayIndex_(headers, day);
  });

  const idx = {
    cursoMandante: findHeaderPreferFirst_(headers, ['CURSO MANDANTE']),
    codigo: findHeaderPreferFirst_(headers, ['CODIGO']),
    titulo: findHeaderPreferFirst_(headers, ['TITULO', 'TÍTULO']),
    secciones: findHeaderPreferFirst_(headers, ['SECCIONES', 'SECCION', 'SECCIÓN', 'SECC.']),
    cupos: findHeaderPreferFirst_(headers, ['CUPOS']),
    listaCruzada: findHeaderPreferFirst_(headers, ['LISTA CRUZADA', 'LC']),
    salaEspecialClas: findHeaderPreferFirst_(headers, ['Sala especial CLAS', 'SALA ESPECIAL CLAS']),
    salaEspecialAyud: findHeaderPreferFirst_(headers, ['Sala especial AYUD', 'SALA ESPECIAL AYUD']),
    salaEspecialLab: findHeaderPreferFirst_(headers, ['Sala especial LAB', 'SALA ESPECIAL LAB']),
    scheduleDays
  };

  const missing = [];
  ['cursoMandante', 'codigo', 'secciones', 'cupos'].forEach(k => {
    if (idx[k] < 0) missing.push(k.toUpperCase());
  });
  REV_DAYS.forEach(day => {
    if (scheduleDays[day.key] < 0) missing.push(day.label);
  });
  if (missing.length) {
    throw new Error('No se encontraron columnas obligatorias para el mapa de calor: ' + missing.join(', '));
  }

  // Cupos por liga (todas las filas, mandantes o no).
  const cuposByRowKey = {};
  const ligaTotals = {};
  const rowsMeta = [];
  dataRows.forEach((row, localIdx) => {
    const rowKey = String(headerRowIdx + 2 + localIdx);
    const ligaKey = idx.listaCruzada >= 0 ? normalizeText_(row[idx.listaCruzada]) : '';
    const seccionKey = normalizeText_(row[idx.secciones]);
    const cupos = parseRequiredBlocks_(row[idx.cupos]);
    rowsMeta.push({ rowKey, ligaKey, seccionKey, cupos });
    if (ligaKey) {
      const k = ligaKey + '||' + seccionKey;
      ligaTotals[k] = (ligaTotals[k] || 0) + cupos;
    }
  });
  rowsMeta.forEach(m => {
    cuposByRowKey[m.rowKey] = m.ligaKey ? ligaTotals[m.ligaKey + '||' + m.seccionKey] : m.cupos;
  });

  const roomCol = { CLAS: idx.salaEspecialClas, AYUD: idx.salaEspecialAyud, LABT: idx.salaEspecialLab };
  const ignored = ['', 'NO', 'N/A', 'NA', '-', 'SALA NORMAL', 'NINGUNA'];

  const activities = [];
  let mandantes = 0;
  const cutoff = timeToMinutes_(MAPA_CALOR_CONFIG.CUTOFF_START);

  dataRows.forEach((row, localIdx) => {
    if (normalizeText_(row[idx.cursoMandante]) !== 'SI') return;

    const codigo = safeStr_(row[idx.codigo]);
    const secciones = safeStr_(row[idx.secciones]);
    if (!codigo && !secciones) return;

    mandantes++;
    const rowKey = String(headerRowIdx + 2 + localIdx);
    const weekly = buildWeeklyScheduleByDayType_(row, scheduleDays);

    REV_DAYS.forEach((day, dayIndex) => {
      MAPA_CALOR_CONFIG.TYPES.forEach(type => {
        (weekly[day.key][type] || []).forEach(ev => {
          // Bloques de 19:30 en adelante no se consideran.
          if (ev.start >= cutoff) return;
          const col = roomCol[type];
          const roomRaw = col >= 0 ? safeStr_(row[col]) : '';
          const isRoom = !ignored.includes(normalizeText_(roomRaw));

          activities.push({
            dayIndex,
            type,
            start: ev.start,
            end: ev.end,
            codigo,
            titulo: safeStr_(row[idx.titulo]) || codigo,
            secciones,
            cupos: cuposByRowKey[rowKey] || 0,
            room: isRoom ? roomRaw : '',
            roomKey: isRoom ? normalizeRoom_(roomRaw) : ''
          });
        });
      });
    });
  });

  return { activities, mandantes };
}

/************************************************************
 * MATRIZ
 ************************************************************/

// options.showComputerRooms: la nota parte con las salas de computación demandadas en el bloque
//   y marca con la sala cada línea que usa una.
// options.showRoomOnEveryLine: agrega la sala especial a cada línea.
function buildHeatmapMatrix_(activities, weightFn, options) {
  const opts = options || {};
  const compKeys = MAPA_CALOR_CONFIG.COMPUTER_ROOMS.map(normalizeRoom_);
  const compLabelByKey = {};
  MAPA_CALOR_CONFIG.COMPUTER_ROOMS.forEach(r => { compLabelByKey[normalizeRoom_(r)] = r; });

  const bands = MAPA_CALOR_CONFIG.BANDS.map(b => ({
    label: b.start + '-' + b.end,
    start: timeToMinutes_(b.start),
    end: timeToMinutes_(b.end)
  }));

  const values = bands.map(() => REV_DAYS.map(() => 0));
  const notes = bands.map(() => REV_DAYS.map(() => []));
  const compRooms = bands.map(() => REV_DAYS.map(() => ({})));

  activities.forEach(a => {
    const isComp = a.roomKey && compKeys.includes(a.roomKey);
    const roomLabel = isComp ? compLabelByKey[a.roomKey] : a.room;

    let line = `${a.titulo} (sec. ${a.secciones}) ${typeLabel_(a.type)}`;
    if ((opts.showComputerRooms && isComp) || (opts.showRoomOnEveryLine && a.room)) {
      line += ` · ${roomLabel}`;
    }

    bands.forEach((band, bi) => {
      if (a.start < band.end && band.start < a.end) {
        values[bi][a.dayIndex] += weightFn(a);
        notes[bi][a.dayIndex].push(line);
        if (isComp) {
          const cr = compRooms[bi][a.dayIndex];
          cr[roomLabel] = (cr[roomLabel] || 0) + 1;
        }
      }
    });
  });

  const noteText = notes.map((r, bi) => r.map((list, di) => {
    if (!list.length) return '';
    const sorted = list.sort((x, y) => x.localeCompare(y));
    const shown = sorted.slice(0, MAPA_CALOR_CONFIG.MAX_NOTE_ITEMS);
    const extra = sorted.length - shown.length;
    let text = shown.join('\n') + (extra > 0 ? `\n… y ${extra} más` : '');

    if (opts.showComputerRooms) {
      const cr = compRooms[bi][di];
      const names = MAPA_CALOR_CONFIG.COMPUTER_ROOMS.filter(n => cr[n]);
      const header = names.length
        ? 'Salas de computación demandadas: ' +
          names.map(n => (cr[n] > 1 ? `${n} (x${cr[n]}, tope)` : n)).join(', ')
        : 'Salas de computación demandadas: ninguna';
      text = header + '\n────────\n' + text;
    }

    return text;
  }));

  return { bands, values, notes: noteText };
}

/************************************************************
 * OUTPUT
 ************************************************************/

function getOrResetMapaSheet_(ss, name) {
  let out = ss.getSheetByName(name);
  if (!out) out = ss.insertSheet(name);
  else {
    out.clear();
    out.clearNotes();
    out.clearConditionalFormatRules();
  }
  return out;
}

function writeMapaHeader_(out, title, data) {
  out.getRange(1, 1).setValue(title).setFontWeight('bold').setFontSize(12);
  out.getRange(2, 1).setValue(
    `Secciones mandantes consideradas: ${data.mandantes}. Una actividad cuenta en cada banda que toca. ` +
    `Bloques de 19:30 en adelante no se consideran. Pasa el cursor sobre una celda para ver qué asignaturas la ocupan. Generado: ` +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy HH:mm')
  ).setFontColor('#666666');
}

// Escribe un bloque y devuelve la última fila usada.
function writeHeatmapBlock_(out, startRow, title, matrix) {
  const nDays = REV_DAYS.length;
  const nBands = matrix.bands.length;

  out.getRange(startRow, 1).setValue(title).setFontWeight('bold');

  const headerRow = startRow + 1;
  const header = ['Banda horaria'].concat(REV_DAYS.map(d => d.label)).concat(['Total']);
  out.getRange(headerRow, 1, 1, header.length).setValues([header])
    .setFontWeight('bold')
    .setBackground('#1F4E78')
    .setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');

  const firstData = headerRow + 1;
  const lastData = headerRow + nBands;
  const totalCol = nDays + 2;

  const rows = matrix.bands.map((b, bi) => [b.label].concat(matrix.values[bi]));
  out.getRange(firstData, 1, nBands, nDays + 1).setValues(rows);
  out.getRange(firstData, 2, nBands, nDays).setNotes(matrix.notes);

  // Total por banda y por día.
  const lastDayLetter = columnLetterMapa_(nDays + 1);
  const totals = [];
  for (let r = firstData; r <= lastData; r++) totals.push([`=SUM(B${r}:${lastDayLetter}${r})`]);
  out.getRange(firstData, totalCol, nBands, 1).setFormulas(totals).setFontWeight('bold');

  const totalRow = lastData + 1;
  const dayTotals = [['Total']];
  for (let c = 2; c <= totalCol; c++) {
    const L = columnLetterMapa_(c);
    dayTotals[0].push(`=SUM(${L}${firstData}:${L}${lastData})`);
  }
  out.getRange(totalRow, 1, 1, totalCol).setValues(dayTotals).setFontWeight('bold').setBackground('#EDEDED');

  out.getRange(firstData, 1, nBands, 1).setFontWeight('bold').setBackground('#F3F3F3');
  out.getRange(firstData, 2, nBands, totalCol - 1).setHorizontalAlignment('center');
  out.getRange(totalRow, 2, 1, totalCol - 1).setHorizontalAlignment('center');
  out.getRange(headerRow, 1, nBands + 2, totalCol).setBorder(true, true, true, true, true, true, '#BFBFBF', SpreadsheetApp.BorderStyle.SOLID);

  // Degradado de calor solo en las celdas día × banda.
  const heatRange = out.getRange(firstData, 2, nBands, nDays);
  const rule = SpreadsheetApp.newConditionalFormatRule()
    .setGradientMinpointWithValue(MAPA_CALOR_CONFIG.COLOR_MIN, SpreadsheetApp.InterpolationType.NUMBER, '0')
    .setGradientMidpointWithValue(MAPA_CALOR_CONFIG.COLOR_MID, SpreadsheetApp.InterpolationType.PERCENTILE, '50')
    .setGradientMaxpoint(MAPA_CALOR_CONFIG.COLOR_MAX)
    .setRanges([heatRange])
    .build();
  const rules = out.getConditionalFormatRules();
  rules.push(rule);
  out.setConditionalFormatRules(rules);

  return totalRow;
}

function formatMapaSheet_(out) {
  out.setColumnWidth(1, 130);
  for (let c = 2; c <= REV_DAYS.length + 2; c++) out.setColumnWidth(c, 95);
  out.setFrozenRows(0);
}

function columnLetterMapa_(col) {
  let s = '';
  let n = col;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
