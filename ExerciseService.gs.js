
/**
 * FORGE - Exercise Library Service
 * Version: 1.0.0
 *
 * Dependencies:
 * - getForgeDatabase()
 * - FORGE_CONFIG
 */

const EXERCISE_ALLOWED_CATEGORIES = [
  'Resistance',
  'Bodyweight',
  'Timed',
  'Distance',
  'Mixed'
];

const EXERCISE_ALLOWED_MUSCLE_ROLES = [
  'Primary',
  'Secondary'
];


/* =====================================================
   INTERNAL HELPERS
===================================================== */

function exGetSheet_(name) {
  const sheet = getForgeDatabase().getSheetByName(name);

  if (!sheet) {
    throw new Error('Tab tidak ditemukan: ' + name);
  }

  return sheet;
}


function exGetHeaders_(sheet) {
  return sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0]
    .map(String);
}


function exReadObjects_(sheet) {
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) return [];

  const headers = exGetHeaders_(sheet);

  return sheet
    .getRange(2, 1, lastRow - 1, headers.length)
    .getValues()
    .map(row => {
      const obj = {};

      headers.forEach((header, index) => {
        obj[header] = row[index];
      });

      return obj;
    });
}



function exAppendObject_(sheet, obj) {
  const headers = exGetHeaders_(sheet);

  const row = headers.map(header =>
    obj[header] !== undefined ? obj[header] : ''
  );

  const rowNumber = sheet.getLastRow() + 1;

  exWriteRowSafely_(sheet, rowNumber, row);
}




function exUpdateObject_(sheet, idColumn, id, updates) {
  const headers = exGetHeaders_(sheet);
  const idIndex = headers.indexOf(idColumn);

  if (idIndex === -1) {
    throw new Error('Kolom ID tidak ditemukan: ' + idColumn);
  }

  const rows = exReadObjects_(sheet);
  const index = rows.findIndex(row => row[idColumn] === id);

  if (index === -1) {
    throw new Error('Data tidak ditemukan: ' + id);
  }

  const rowNumber = index + 2;
  const current = rows[index];
  const updated = { ...current, ...updates };

  const values = headers.map(header =>
    updated[header] ?? ''
  );

  exWriteRowSafely_(sheet, rowNumber, values);
}



function exNewId_(prefix) {
  return prefix + '_' + Utilities.getUuid().replace(/-/g, '');
}


function exNow_() {
  return new Date().toISOString();
}


function exRequireString_(value, field) {
  if (typeof value !== 'string' || !value.trim()) {
    throw new Error(field + ' wajib diisi.');
  }

  return value.trim();
}


function exEnsureColumn_(sheet, columnName) {
  const headers = exGetHeaders_(sheet);

  if (!headers.includes(columnName)) {
    const newColumn = sheet.getLastColumn() + 1;

    sheet.getRange(1, newColumn)
      .setValue(columnName)
      .setFontWeight('bold');

    sheet.autoResizeColumn(newColumn);
  }
}


function exWithLock_(callback) {
  const lock = LockService.getScriptLock();

  lock.waitLock(15000);

  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}


function exWriteRowSafely_(sheet, rowNumber, values) {
  const range = sheet.getRange(
    rowNumber,
    1,
    1,
    values.length
  );

  // Lindungi nilai string agar tidak otomatis diubah Sheets.
  values.forEach((value, index) => {
    if (typeof value === 'string') {
      sheet.getRange(rowNumber, index + 1)
        .setNumberFormat('@');
    }
  });

  range.setValues([values]);
}


/* =====================================================
   VALIDATION
===================================================== */

function exValidateCategory_(category) {
  if (!EXERCISE_ALLOWED_CATEGORIES.includes(category)) {
    throw new Error(
      'Kategori tidak valid. Pilihan: ' +
      EXERCISE_ALLOWED_CATEGORIES.join(', ')
    );
  }
}


function exValidateMuscles_(muscles) {
  if (!Array.isArray(muscles) || muscles.length === 0) {
    throw new Error('Minimal satu muscle group harus ditentukan.');
  }

  const primary = muscles.filter(
    item => item.role === 'Primary'
  );

  if (primary.length === 0) {
    throw new Error('Minimal satu Primary muscle diperlukan.');
  }

  const seen = new Set();

  muscles.forEach(item => {
    const name = exRequireString_(
      item.muscleGroup,
      'Muscle group'
    );

    if (!EXERCISE_ALLOWED_MUSCLE_ROLES.includes(item.role)) {
      throw new Error('Muscle role tidak valid: ' + item.role);
    }

    const key = name.toLowerCase();

    if (seen.has(key)) {
      throw new Error('Muscle group duplikat: ' + name);
    }

    seen.add(key);
  });
}


function exValidateMetrics_(metrics) {
  if (!Array.isArray(metrics) || metrics.length === 0) {
    throw new Error('Minimal satu metric harus dipilih.');
  }

  const definitions = exReadObjects_(
    exGetSheet_('METRIC_DEFINITIONS')
  );

  const activeDefinitions = definitions.filter(
    item => item.is_active === true
  );

  const seen = new Set();

  metrics.forEach(metric => {
    const id = exRequireString_(
      metric.metricDefinitionId,
      'Metric definition ID'
    );

    const definition = activeDefinitions.find(
      item => item.metric_definition_id === id
    );

    if (!definition) {
      throw new Error('Metric tidak ditemukan atau tidak aktif: ' + id);
    }

    if (seen.has(id)) {
      throw new Error('Metric duplikat: ' + definition.metric_name);
    }

    seen.add(id);

    if (
      metric.unit !== undefined &&
      typeof metric.unit !== 'string'
    ) {
      throw new Error('Unit harus berupa teks.');
    }

    if (
      metric.isRequired !== undefined &&
      typeof metric.isRequired !== 'boolean'
    ) {
      throw new Error('isRequired harus berupa boolean.');
    }
  });
}


/* =====================================================
   INTERNAL RELATION MANAGEMENT
===================================================== */

function exSaveMuscles_(exerciseId, muscles) {
  const sheet = exGetSheet_('EXERCISE_MUSCLES');

  muscles.forEach(item => {
    exAppendObject_(sheet, {
      exercise_muscle_id: exNewId_('EM'),
      exercise_id: exerciseId,
      muscle_group: item.muscleGroup.trim(),
      muscle_role: item.role
    });
  });
}


function exSaveEquipment_(exerciseId, equipment) {
  const sheet = exGetSheet_('EXERCISE_EQUIPMENT');

  equipment.forEach(name => {
    exAppendObject_(sheet, {
      exercise_equipment_id: exNewId_('EE'),
      exercise_id: exerciseId,
      equipment_name: name.trim()
    });
  });
}


function exSaveMetrics_(exerciseId, metrics) {
  const metricSheet = exGetSheet_('EXERCISE_METRICS');

  const definitions = exReadObjects_(
    exGetSheet_('METRIC_DEFINITIONS')
  );

  metrics.forEach((metric, index) => {
    const definition = definitions.find(
      item =>
        item.metric_definition_id === metric.metricDefinitionId
    );

    exAppendObject_(metricSheet, {
      metric_id: exNewId_('EMT'),
      exercise_id: exerciseId,
      metric_name: definition.metric_name,
      metric_type: definition.metric_type,
      unit: metric.unit !== undefined
        ? metric.unit
        : definition.default_unit,
      sequence: metric.sequence ?? index + 1,
      is_required: metric.isRequired ?? true,
      metric_definition_id: definition.metric_definition_id,
      is_active: true
    });
  });
}


function exDeactivateRelations_(exerciseId) {
  const database = getForgeDatabase();

  // Relasi parameter: nonaktifkan, jangan hapus.
  const metricSheet = database.getSheetByName('EXERCISE_METRICS');

  exEnsureColumn_(metricSheet, 'is_active');

  const metrics = exReadObjects_(metricSheet);

  metrics.forEach((item, index) => {
    if (
      item.exercise_id === exerciseId &&
      item.is_active !== false
    ) {
      exUpdateObject_(
        metricSheet,
        'metric_id',
        item.metric_id,
        { is_active: false }
      );
    }
  });

  // Relasi otot dan equipment hanya konfigurasi master.
  // Riwayat aktual tersimpan melalui snapshot.
  ['EXERCISE_MUSCLES', 'EXERCISE_EQUIPMENT'].forEach(name => {
    const sheet = database.getSheetByName(name);
    const headers = exGetHeaders_(sheet);
    const idColumn = name === 'EXERCISE_MUSCLES'
      ? 'exercise_muscle_id'
      : 'exercise_equipment_id';

    const rows = exReadObjects_(sheet);

    rows.forEach(item => {
      if (item.exercise_id === exerciseId) {
        exUpdateObject_(
          sheet,
          idColumn,
          item[idColumn],
          { is_active: false }
        );
      }
    });

    exEnsureColumn_(sheet, 'is_active');
  });
}


/* =====================================================
   CREATE
===================================================== */

/**
 * Contoh:
 * createExercise(){
 *   exerciseName: 'Dumbbell Floor Press',
 *   category: 'Resistance',
 *   muscles: [
 *     { muscleGroup: 'Chest', role: 'Primary' },
 *     { muscleGroup: 'Triceps', role: 'Secondary' }
 *   ],
 *   equipment: ['Dumbbell'],
 *   metrics: [
 *     { metricDefinitionId: 'METRIC_WEIGHT', unit: 'kg' },
 *     { metricDefinitionId: 'METRIC_REPS', unit: 'reps' },
 *     { metricDefinitionId: 'METRIC_RPE', unit: '1-10', isRequired: false }
 *   ]
 * });
 */

function createExercise(payload) {
  return exWithLock_(() => {
    if (!payload || typeof payload !== 'object') {
      throw new Error('Payload exercise tidak valid.');
    }

    const name = exRequireString_(
      payload.exerciseName,
      'Exercise name'
    );

    const category = exRequireString_(
      payload.category,
      'Category'
    );

    exValidateCategory_(category);
    exValidateMuscles_(payload.muscles);
    exValidateMetrics_(payload.metrics);

    if (
      !Array.isArray(payload.equipment) ||
      payload.equipment.length === 0
    ) {
      throw new Error('Minimal satu equipment harus ditentukan.');
    }

    const equipment = payload.equipment.map(item =>
      exRequireString_(item, 'Equipment')
    );

    if (
      new Set(equipment.map(item => item.toLowerCase())).size !==
      equipment.length
    ) {
      throw new Error('Equipment duplikat ditemukan.');
    }

    const sheet = exGetSheet_('EXERCISES');
    const existing = exReadObjects_(sheet);

    if (existing.some(
      item => String(item.exercise_name).toLowerCase() === name.toLowerCase()
        && item.is_active === true
    )) {
      throw new Error('Exercise dengan nama tersebut sudah ada.');
    }

    const id = exNewId_('EX');
    const now = exNow_();

    exAppendObject_(sheet, {
      exercise_id: id,
      exercise_name: name,
      category: category,
      muscle_group: payload.muscles
        .filter(item => item.role === 'Primary')
        .map(item => item.muscleGroup)
        .join(', '),
      equipment: equipment.join(', '),
      is_active: true,
      created_at: now,
      updated_at: now
    });

    exSaveMuscles_(id, payload.muscles);
    exSaveEquipment_(id, equipment);
    exSaveMetrics_(id, payload.metrics);

    return getExerciseById(id);
  });
}


/* =====================================================
   READ
===================================================== */

function getExercises(includeInactive) {
  const sheet = exGetSheet_('EXERCISES');
  const exercises = exReadObjects_(sheet);

  return exercises
    .filter(item => includeInactive === true || item.is_active === true)
    .map(item => getExerciseById(item.exercise_id));
}


function getExerciseById(exerciseId) {
  const id = exRequireString_(exerciseId, 'Exercise ID');

  const exercise = exReadObjects_(
    exGetSheet_('EXERCISES')
  ).find(item => item.exercise_id === id);

  if (!exercise) {
    throw new Error('Exercise tidak ditemukan: ' + id);
  }

  const muscles = exReadObjects_(
    exGetSheet_('EXERCISE_MUSCLES')
  )
    .filter(item =>
      item.exercise_id === id && item.is_active !== false
    )
    .map(item => ({
      muscleGroup: item.muscle_group,
      role: item.muscle_role
    }));

  const equipment = exReadObjects_(
    exGetSheet_('EXERCISE_EQUIPMENT')
  )
    .filter(item =>
      item.exercise_id === id && item.is_active !== false
    )
    .map(item => item.equipment_name);

  const metrics = exReadObjects_(
    exGetSheet_('EXERCISE_METRICS')
  )
    .filter(item =>
      item.exercise_id === id && item.is_active !== false
    )
    .sort((a, b) => Number(a.sequence) - Number(b.sequence))
    .map(item => ({
      metricId: item.metric_id,
      metricDefinitionId: item.metric_definition_id,
      name: item.metric_name,
      type: item.metric_type,
      unit: item.unit,
      sequence: item.sequence,
      isRequired: item.is_required
    }));

  return {
    exerciseId: exercise.exercise_id,
    exerciseName: exercise.exercise_name,
    category: exercise.category,
    muscles: muscles,
    equipment: equipment,
    metrics: metrics,
    isActive: exercise.is_active,
    createdAt: exercise.created_at,
    updatedAt: exercise.updated_at
  };
}


/* =====================================================
   UPDATE
===================================================== */

/**
 * Semua properti bersifat opsional.
 * Relasi diganti hanya jika properti terkait dikirim.
 */

function updateExercise(exerciseId, payload) {
  return exWithLock_(() => {
    const id = exRequireString_(exerciseId, 'Exercise ID');
    const current = getExerciseById(id);

    if (!current.isActive) {
      throw new Error('Exercise tidak aktif.');
    }

    if (!payload || typeof payload !== 'object') {
      throw new Error('Payload update tidak valid.');
    }

    const updates = {
      updated_at: exNow_()
    };

    if (payload.exerciseName !== undefined) {
      updates.exercise_name = exRequireString_(
        payload.exerciseName,
        'Exercise name'
      );
    }

    if (payload.category !== undefined) {
      exValidateCategory_(payload.category);
      updates.category = payload.category;
    }

    if (payload.muscles !== undefined) {
      exValidateMuscles_(payload.muscles);
      updates.muscle_group = payload.muscles
        .filter(item => item.role === 'Primary')
        .map(item => item.muscleGroup)
        .join(', ');
    }

    if (payload.equipment !== undefined) {
      if (
        !Array.isArray(payload.equipment) ||
        payload.equipment.length === 0
      ) {
        throw new Error('Minimal satu equipment harus ditentukan.');
      }

      payload.equipment.forEach(item =>
        exRequireString_(item, 'Equipment')
      );

      updates.equipment = payload.equipment.join(', ');
    }

    const sheet = exGetSheet_('EXERCISES');

    exUpdateObject_(
      sheet,
      'exercise_id',
      id,
      updates
    );

    // Ganti konfigurasi relasi hanya jika dikirim.
    if (
      payload.muscles !== undefined ||
      payload.equipment !== undefined ||
      payload.metrics !== undefined
    ) {
      exDeactivateRelations_(id);

      if (payload.muscles !== undefined) {
        exSaveMuscles_(id, payload.muscles);
      } else {
        exSaveMuscles_(id, current.muscles);
      }

      if (payload.equipment !== undefined) {
        exSaveEquipment_(id, payload.equipment);
      } else {
        exSaveEquipment_(id, current.equipment);
      }

      if (payload.metrics !== undefined) {
        exValidateMetrics_(payload.metrics);
        exSaveMetrics_(id, payload.metrics);
      } else {
        // Pertahankan metric yang masih aktif.
        const oldMetrics = current.metrics.map(item => ({
          metricDefinitionId: item.metricDefinitionId,
          unit: item.unit,
          isRequired: item.isRequired,
          sequence: item.sequence
        }));

        exSaveMetrics_(id, oldMetrics);
      }
    }

    return getExerciseById(id);
  });
}


/* =====================================================
   DEACTIVATE
===================================================== */

function testCreateExercise() {
  const result = createExercise({
    exerciseName: 'Test Exercise Format 1-10',
    category: 'Resistance',

    muscles: [
      { muscleGroup: 'Chest', role: 'Primary' },
      { muscleGroup: 'Triceps', role: 'Secondary' },
      { muscleGroup: 'Shoulders', role: 'Secondary' }
    ],

    equipment: ['Dumbbell'],

    metrics: [
      {
        metricDefinitionId: 'METRIC_WEIGHT',
        unit: 'kg',
        isRequired: true
      },
      {
        metricDefinitionId: 'METRIC_REPS',
        unit: 'reps',
        isRequired: true
      },
      {
        metricDefinitionId: 'METRIC_RPE',
        unit: '1-10',
        isRequired: false
      },
      {
        metricDefinitionId: 'METRIC_NOTES',
        unit: '',
        isRequired: false
      }
    ]
  });

  Logger.log(JSON.stringify(result, null, 2));
  return result;
}


function repairRpeUnit() {
  const database = getForgeDatabase();

  const definitionSheet = database.getSheetByName('METRIC_DEFINITIONS');
  const metricSheet = database.getSheetByName('EXERCISE_METRICS');

  const definitions = exReadObjects_(definitionSheet);
  const rpeDefinition = definitions.find(
    item => item.metric_definition_id === 'METRIC_RPE'
  );

  if (!rpeDefinition) {
    throw new Error('Definisi RPE tidak ditemukan.');
  }

  const definitionRow = definitions.indexOf(rpeDefinition) + 2;
  const definitionColumn =
    exGetHeaders_(definitionSheet).indexOf('default_unit') + 1;

  const cell = definitionSheet.getRange(definitionRow, definitionColumn);
  cell.setNumberFormat('@');
  cell.setValue('1-10');

  const metrics = exReadObjects_(metricSheet);
  const headers = exGetHeaders_(metricSheet);
  const unitColumn = headers.indexOf('unit') + 1;

  metrics.forEach((item, index) => {
    if (item.metric_definition_id === 'METRIC_RPE') {
      const metricCell = metricSheet.getRange(index + 2, unitColumn);
      metricCell.setNumberFormat('@');
      metricCell.setValue('1-10');
    }
  });

  Logger.log('RPE unit berhasil diperbaiki.');
}


function testReadExercise() {
  const result = getExerciseById(
    'EX_7df86ea6490f4801be642f2e225baaf6'
  );

  Logger.log(JSON.stringify(result, null, 2));
  return result;
}
