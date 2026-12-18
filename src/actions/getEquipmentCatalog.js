/**
 * Reads the equipment list. Returns one entry per exercise: { name, equipments, row }.
 * Equipments are the non-empty cells of the row, in order (the first one is the default).
 * The "no equipment" marker is read as an empty string, and a row without any
 * equipment gives a single empty equipment.
 */
function getEquipmentCatalog(equipmentListSheet) {
  const lastRow = equipmentListSheet.getLastRow();
  const lastCol = equipmentListSheet.getLastColumn();
  if (lastRow < EQUIPMENT_LIST_FIRST_ROW) return [];

  const values = equipmentListSheet
    .getRange(EQUIPMENT_LIST_FIRST_ROW, EQUIPMENT_LIST_START_COL, lastRow - EQUIPMENT_LIST_FIRST_ROW + 1, lastCol - EQUIPMENT_LIST_START_COL + 1)
    .getValues();

  return values
    .map((row, i) => {
      const equipments = row
        .slice(1)
        .map(cell => String(cell).trim())
        .filter(cell => cell !== '')
        .map(normalizeEquipment);
      return {
        name: String(row[0]).trim(),
        equipments: equipments.length > 0 ? equipments : [''],
        row: EQUIPMENT_LIST_FIRST_ROW + i
      };
    })
    .filter(entry => entry.name !== '');
}


// ---------------------------------------------------------------------------
// Helpers: reading and writing the (exercise, equipment) pairs.
// Used by getEquipmentCatalog, getExerciseListKeys, saveWorkout,
// generateWorkoutTable, regenerateRowFromExerciseList and onEdit.
// ---------------------------------------------------------------------------

/**
 * Normalizes an equipment cell: trims it and reads the "no equipment" marker as ''.
 */
function normalizeEquipment(cellValue) {
  const equipment = String(cellValue).trim();
  return equipment === NO_EQUIPMENT_MARKER ? '' : equipment;
}


/**
 * Equipment as written in a cell: the "no equipment" marker when there is none.
 */
function displayEquipment(equipment) {
  const normalized = normalizeEquipment(equipment);
  return normalized === '' ? NO_EQUIPMENT_MARKER : normalized;
}


/**
 * Builds the lookup key of an (exercise, equipment) pair.
 */
function exerciseKey(exerciseName, equipment) {
  return String(exerciseName).trim() + EXERCISE_KEY_SEPARATOR + normalizeEquipment(equipment);
}


/**
 * Default equipment of an exercise (first one of its row in the catalog).
 * Returns '' when the exercise is not in the catalog or has no equipment.
 */
function getDefaultEquipment(equipmentCatalog, exerciseName) {
  const entry = equipmentCatalog.find(e => e.name === String(exerciseName).trim());
  return entry ? entry.equipments[0] : '';
}