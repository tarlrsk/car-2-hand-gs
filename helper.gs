/**
 * Finds the 1-based column indices for an array of header names in the specified row.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet The sheet object.
 * @param {string[]} headerNames An array of header names.
 * @param {number} [headerRowNo=1] The row number where the headers are located. Defaults to 1.
 * @returns {number[]} An array of 1-based column indices, or 0 if not found.
 */
function getColumnIndicesByHeaders(sheet, headerNames, headerRowNo = 1) {
  // 1. Get all headers from the sheet's first row efficiently.
  const allHeaders = sheet
    .getRange(headerRowNo, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  // 2. Map the array of target header names to their column indices.
  const indices = headerNames.map((targetHeader) => {
    // Convert target header to lowercase for case-insensitive matching
    const target = targetHeader.trim().toLowerCase();

    // Find the index of the matching header in the allHeaders array
    // The findIndex method returns the 0-based index, or -1 if not found.
    const columnIndex = allHeaders.findIndex(
      (header) => header.toString().trim().toLowerCase() === target
    );

    // Convert 0-based index to 1-based column number (add 1).
    // If not found (-1), return 0 or -1 (using 0 here for error checking simplicity).
    return columnIndex !== -1 ? columnIndex + 1 : 0;
  });

  return indices;
}

/**
 * Creates an array of a specified length, filled with empty strings ("").
 * @param {number} length The desired length of the array (e.g., 20 for 20 columns).
 * @returns {string[]} An array of empty strings.
 */
function createEmptyRowArray(length) {
  // Creates an array of length 'length' and fills it with empty strings.
  return new Array(length).fill("");
}

/**
 * Checks a sheet for the existence of a row based on a COMPOSITE UNIQUE KEY.
 * * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet The destination sheet object.
 * @param {Array<any>} valuesToCheck An array of values (e.g., [Task, DueDate]).
 * @param {Array<number>} columnsToCheck An array of 1-based column indices in the destination sheet (e.g., [1, 2] for Columns A and B).
 * @returns {boolean} True if a matching row is found, false otherwise.
 */
function isCompositeKeyPresent(sheet, valuesToCheck, columnsToCheck) {
  // Get all data from the sheet.
  const data = sheet.getDataRange().getValues();

  // Iterate over each row in the destination sheet.
  for (let i = 0; i < data.length; i++) {
    let matchCount = 0;

    // Iterate over each part of the unique key.
    for (let j = 0; j < valuesToCheck.length; j++) {
      // Get the 0-based index for the destination column (column - 1)
      const destColIndex = columnsToCheck[j] - 1;

      let isMatch = false;
      const destValue = data[i][destColIndex];
      const sourceValue = valuesToCheck[j];

      // 1. Check if both are Date objects.
      if (destValue instanceof Date && sourceValue instanceof Date) {
        // Compare dates using their internal numerical value (timestamp) for reliability
        if (destValue.getTime() === sourceValue.getTime()) {
          isMatch = true;
        }
      }
      // 2. Otherwise, use string comparison (suitable for numbers and strings).
      else if (destValue.toString() === sourceValue.toString()) {
        isMatch = true;
      }

      if (isMatch) {
        matchCount++;
      }
    }

    // If all parts of the unique key matched, the row is present.
    if (matchCount === valuesToCheck.length) {
      return true;
    }
  }

  return false;
}
