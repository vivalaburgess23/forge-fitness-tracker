
const FORGE_CONFIG = {
  DATABASE_NAME: 'FORGE_DATABASE',
  TIMEZONE: 'Asia/Jakarta',
  VERSION: '1.0.0'
};

const FORGE_SCHEMA = {
  EXERCISES: [
    'exercise_id',
    'exercise_name',
    'category',
    'muscle_group',
    'equipment',
    'is_active',
    'created_at',
    'updated_at'
  ],

  EXERCISE_METRICS: [
    'metric_id',
    'exercise_id',
    'metric_name',
    'metric_type',
    'unit',
    'sequence',
    'is_required'
  ],

  PROGRAMS: [
    'program_id',
    'program_name',
    'description',
    'is_active',
    'created_at',
    'updated_at'
  ],

  PROGRAM_EXERCISES: [
    'program_exercise_id',
    'program_id',
    'exercise_id',
    'sequence',
    'notes'
  ],

  PROGRAM_TARGET_VALUES: [
    'target_value_id',
    'program_exercise_id',
    'metric_id',
    'target_value'
  ],

  CALENDAR: [
    'calendar_id',
    'program_id',
    'scheduled_date',
    'status',
    'notes',
    'created_at',
    'updated_at'
  ],

  WORKOUT_SESSIONS: [
    'session_id',
    'calendar_id',
    'session_name',
    'session_date',
    'start_time',
    'end_time',
    'status',
    'notes',
    'created_at',
    'updated_at'
  ],

  SESSION_EXERCISES: [
    'session_exercise_id',
    'session_id',
    'exercise_id',
    'exercise_name_snapshot',
    'category_snapshot',
    'sequence',
    'notes'
  ],

  SESSION_METRICS: [
    'session_metric_id',
    'session_exercise_id',
    'metric_name_snapshot',
    'metric_type_snapshot',
    'unit_snapshot',
    'sequence',
    'is_required'
  ],

  SET_RECORDS: [
    'set_id',
    'session_exercise_id',
    'set_number',
    'status',
    'notes',
    'created_at',
    'updated_at'
  ],

  SET_METRIC_VALUES: [
    'value_id',
    'set_id',
    'session_metric_id',
    'numeric_value',
    'text_value'
  ],

  SETTINGS: [
    'setting_key',
    'setting_value',
    'description'
  ],

  APP_LOG: [
    'log_id',
    'timestamp',
    'level',
    'source',
    'message'
  ]
};

function setupForgeDatabase() {
  const props = PropertiesService.getScriptProperties();
  const existingId = props.getProperty('FORGE_DATABASE_ID');

  if (existingId) {
    throw new Error(
      'Database FORGE sudah pernah dibuat. Setup dibatalkan agar tidak membuat duplikat.'
    );
  }

  const spreadsheet = SpreadsheetApp.create(
    FORGE_CONFIG.DATABASE_NAME
  );

  spreadsheet.setSpreadsheetTimeZone(FORGE_CONFIG.TIMEZONE);

  const firstSheet = spreadsheet.getSheets()[0];
  const tableNames = Object.keys(FORGE_SCHEMA);

  firstSheet.setName(tableNames[0]);

  tableNames.forEach((tableName, index) => {
    const sheet = index === 0
      ? firstSheet
      : spreadsheet.insertSheet(tableName);

    const headers = FORGE_SCHEMA[tableName];

    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold');

    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  });

  props.setProperty(
    'FORGE_DATABASE_ID',
    spreadsheet.getId()
  );

  props.setProperty(
    'FORGE_DATABASE_VERSION',
    FORGE_CONFIG.VERSION
  );

  Logger.log('FORGE database berhasil dibuat.');
  Logger.log('Database URL: ' + spreadsheet.getUrl());

  return spreadsheet.getUrl();
}

function getForgeDatabase() {
  const databaseId = PropertiesService
    .getScriptProperties()
    .getProperty('FORGE_DATABASE_ID');

  if (!databaseId) {
    throw new Error('Database FORGE belum dikonfigurasi.');
  }

  return SpreadsheetApp.openById(databaseId);
}

function testForgeDatabase() {
  const database = getForgeDatabase();
  const sheets = database.getSheets();

  const result = {
    databaseName: database.getName(),
    spreadsheetId: database.getId(),
    totalSheets: sheets.length,
    sheetNames: sheets.map(sheet => sheet.getName()),
    timezone: database.getSpreadsheetTimeZone()
  };

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}

function upgradeForgeExerciseLibrary() {
  const database = getForgeDatabase();

  const newSheets = {
    EXERCISE_MUSCLES: [
      'exercise_muscle_id',
      'exercise_id',
      'muscle_group',
      'muscle_role'
    ],

    EXERCISE_EQUIPMENT: [
      'exercise_equipment_id',
      'exercise_id',
      'equipment_name'
    ]
  };

  Object.entries(newSheets).forEach(([name, headers]) => {
    let sheet = database.getSheetByName(name);

    if (!sheet) {
      sheet = database.insertSheet(name);

      sheet.getRange(1, 1, 1, headers.length)
        .setValues([headers])
        .setFontWeight('bold');

      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, headers.length);
    }
  });

  PropertiesService.getScriptProperties()
    .setProperty('FORGE_DATABASE_VERSION', '1.1.0');

  const result = {
    databaseName: database.getName(),
    totalSheets: database.getSheets().length,
    newSheets: Object.keys(newSheets),
    version: '1.1.0'
  };

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}

function upgradeForgeMetricDefinitions() {
  const database = getForgeDatabase();

  // Definisi katalog parameter bawaan
  const headers = [
    'metric_definition_id',
    'metric_name',
    'metric_type',
    'default_unit',
    'min_value',
    'max_value',
    'is_system',
    'is_active',
    'created_at'
  ];

  let sheet = database.getSheetByName('METRIC_DEFINITIONS');

  if (!sheet) {
    sheet = database.insertSheet('METRIC_DEFINITIONS');

    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold');

    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
  }

  // Pastikan kolom relasi tersedia tanpa menghapus data lama
  const exerciseMetrics = database.getSheetByName('EXERCISE_METRICS');

  if (!exerciseMetrics) {
    throw new Error('Tab EXERCISE_METRICS tidak ditemukan.');
  }

  const currentHeaders = exerciseMetrics
    .getRange(1, 1, 1, exerciseMetrics.getLastColumn())
    .getValues()[0];

  if (!currentHeaders.includes('metric_definition_id')) {
    const newColumn = exerciseMetrics.getLastColumn() + 1;

    exerciseMetrics.getRange(1, newColumn)
      .setValue('metric_definition_id')
      .setFontWeight('bold');

    exerciseMetrics.autoResizeColumn(newColumn);
  }

  // Parameter bawaan FORGE
  const defaults = [
    ['METRIC_WEIGHT', 'Weight', 'Number', 'kg', 0, '', true, true],
    ['METRIC_REPS', 'Reps', 'Number', 'reps', 0, '', true, true],
    ['METRIC_DURATION', 'Duration', 'Number', 'seconds', 0, '', true, true],
    ['METRIC_DISTANCE', 'Distance', 'Number', 'meters', 0, '', true, true],
    ['METRIC_ROUNDS', 'Rounds', 'Number', 'rounds', 0, '', true, true],
    ['METRIC_RPE', 'RPE', 'Number', '1-10', 1, 10, true, true],
    ['METRIC_NOTES', 'Notes', 'Text', '', '', '', true, true]
  ];

  const existingIds = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 1)
        .getValues()
        .flat()
    : [];

  const existingSet = new Set(existingIds);

  const now = new Date();

  const rowsToInsert = defaults
    .filter(item => !existingSet.has(item[0]))
    .map(item => [...item, now]);

  if (rowsToInsert.length > 0) {
    sheet.getRange(
      sheet.getLastRow() + 1,
      1,
      rowsToInsert.length,
      headers.length
    ).setValues(rowsToInsert);
  }

  PropertiesService.getScriptProperties()
    .setProperty('FORGE_DATABASE_VERSION', '1.2.0');

  const result = {
    databaseName: database.getName(),
    totalSheets: database.getSheets().length,
    metricDefinitions: sheet.getLastRow() - 1,
    newDefinitions: rowsToInsert.length,
    version: '1.2.0'
  };

  Logger.log(JSON.stringify(result, null, 2));

  return result;
}
