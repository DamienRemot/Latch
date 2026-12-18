/**
 * Makes sure an (exercise, equipment) pair is in the equipment catalog.
 * Updates equipmentCatalog (in memory) to match the sheet.
 * An empty equipment is not added to an exercise that already has some (most likely
 * an oversight). Returns true if something was added.
 */
function addEquipmentToCatalog(equipmentListSheet, equipmentCatalog, exerciseName, equipment) {
  const name = String(exerciseName).trim();
  const normalized = normalizeEquipment(equipment);
  const entry = equipmentCatalog.find(e => e.name === name);

  // unknown exercise: new row at the bottom, the equipment becomes the default
  if (!entry) {
    const newRow = Math.max(equipmentListSheet.getLastRow(), EQUIPMENT_LIST_HEADER_ROW) + 1;
    equipmentListSheet
      .getRange(newRow, EQUIPMENT_LIST_START_COL)
      .setValue(name);
    equipmentListSheet
      .getRange(newRow, EQUIPMENT_LIST_FIRST_EQUIPMENT_COL)
      .setValue(displayEquipment(equipment));
    formatNewEquipmentRow(equipmentListSheet, newRow);
    equipmentCatalog.push({ name: name, equipments: [normalized], row: newRow });
    return true;
  }

  // known exercise and equipment: nothing to do
  if (entry.equipments.includes(normalized)) return false;
  if (normalized === '') return false;

  // known exercise, new equipment: first free cell after the last filled one
  const lastCol = equipmentListSheet.getLastColumn();
  const rowValues = equipmentListSheet
    .getRange(entry.row, EQUIPMENT_LIST_FIRST_EQUIPMENT_COL, 1, Math.max(lastCol - EQUIPMENT_LIST_FIRST_EQUIPMENT_COL + 1, 1))
    .getValues()[0];
  let lastFilledIndex = -1;
  rowValues.forEach((cell, i) => {
    if (String(cell).trim() !== '') lastFilledIndex = i;
  });
  const targetCol = EQUIPMENT_LIST_FIRST_EQUIPMENT_COL + lastFilledIndex + 1;

  // the row is full: add a new column (style, then header "Matériel N")
  if (targetCol > lastCol) {
    formatNewEquipmentColumn(equipmentListSheet, targetCol);
    equipmentListSheet
      .getRange(EQUIPMENT_LIST_HEADER_ROW, targetCol)
      .setValue(EQUIPMENT_LIST_HEADER_LABEL + (targetCol - EQUIPMENT_LIST_FIRST_EQUIPMENT_COL + 1));
  }

  equipmentListSheet
    .getRange(entry.row, targetCol)
    .setValue(displayEquipment(equipment));

  // a row with no filled cell had a placeholder '' as default: the new equipment replaces it
  if (lastFilledIndex === -1) {
    entry.equipments = [normalized];
  } else {
    entry.equipments.push(normalized);
  }
  return true;
}