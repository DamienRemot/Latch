/**
 * Fills the equipment cell of a workout row: the default equipment of the exercise
 * (first one of its row in the equipment catalog) and a dropdown with all its
 * equipments. Typing a value outside the list is allowed (a warning is shown): the
 * new (exercise, equipment) pair is added to the exercise list and to the equipment
 * catalog when the workout is saved. Returns the equipment written ('' if none).
 */
function fillEquipmentCell(workoutSheet, workoutRow, equipmentCatalog, exerciseName) {
  const equipmentCell = workoutSheet.getRange(workoutRow, WORKOUT_EQUIPMENT_COL);
  const entry = equipmentCatalog.find(e => e.name === String(exerciseName).trim());

  // exercise unknown to the catalog: nothing to propose
  if (!entry) {
    equipmentCell.clearContent();
    equipmentCell.clearDataValidations();
    return '';
  }

  const defaultEquipment = entry.equipments[0];
  equipmentCell.setValue(displayEquipment(defaultEquipment));
  setEquipmentDropdown(equipmentCell, entry);
  return defaultEquipment;
}


// ---------------------------------------------------------------------------
// Helper: equipment dropdown of a workout row.
// Used by fillEquipmentCell and saveWorkout.
// ---------------------------------------------------------------------------

/**
 * Sets (or clears) the equipment dropdown of a workout row, from its catalog entry.
 * A dropdown only makes sense when there is a choice; values outside the list are
 * accepted with a warning.
 */
function setEquipmentDropdown(equipmentCell, entry) {
  const options = entry ? entry.equipments.map(displayEquipment) : [];
  if (options.length > 1) {
    equipmentCell.setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(options, true)
        .setAllowInvalid(true)
        .build()
    );
  } else {
    equipmentCell.clearDataValidations();
  }
}