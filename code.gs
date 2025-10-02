/**
 * @OnlyCurrentDoc
 */
function onEdit(e) {
  Logger.log("--- Script Execution Started ---");

  // --- CONFIGURATION ---
  const sourceSheetName = "สต็อกทั้งหมด เริ่มวันที่ 24/09/65";
  const destinationSheetName = "รถขายแล้ว ปี 2568";
  const DESTINATION_TOTAL_COLUMNS = 30; // Total width of the destination sheet
  const STATUS_VALUE_TRIGGER = "Sold"; // The value that triggers the transfer

  const sheet = e.source.getActiveSheet();

  // 1. PERFORMANCE CHECK: Exit immediately if not on the source sheet
  if (
    sheet.getName().toString().trim().toLowerCase() !==
    sourceSheetName.toString().trim().toLowerCase()
  ) {
    Logger.log(
      `Exiting: Not on the source sheet (${sheet.getName()}). Expected: ${sourceSheetName}`
    );
    return;
  }

  // --- SOURCE HEADER DEFINITION ---
  const REQUIRED_HEADERS = [
    "สถานะ",
    "รหัสรถ/วันซื้อเข้า",
    "สายซื้อเข้า",
    "วันที่รถเข้า",
    "ทะเบียนรถ",
    "ยี่ห้อรถ",
    "รุ่น",
    "สี",
    "ปี",
    "ไมล์",
    "ราคาขาย",
    "แคมเปญ",
    "คอมเซล",
    "รูปรถส่งลูกค้า",
    "เช็คต้น +เลขไมล์",
    "ตรวจ inspection",
  ];

  // Dynamically find all source column indices
  const [
    statusColumn,
    carIdEntryDateColumn,
    purchaseLineColumn,
    entryDateColumn,
    licensePlateColumn,
    makeColumn,
    modelColumn,
    colorColumn,
    yearColumn,
    mileageColumn,
    sellingPriceColumn,
    campaignColumn,
    comSellColumn,
    customerPhotoColumn,
    costMileageCheckColumn,
    inspectionCheckColumn,
  ] = getColumnIndicesByHeaders(sheet, REQUIRED_HEADERS, 2);

  // Create an array of all indices for the missing column check
  const allSourceColumns = [
    statusColumn,
    carIdEntryDateColumn,
    purchaseLineColumn,
    entryDateColumn,
    licensePlateColumn,
    makeColumn,
    modelColumn,
    colorColumn,
    yearColumn,
    mileageColumn,
    sellingPriceColumn,
    campaignColumn,
    comSellColumn,
    customerPhotoColumn,
    costMileageCheckColumn,
    inspectionCheckColumn,
  ];

  // 2. CHECK: Ensure all required source headers were found (index > 0)
  if (allSourceColumns.some((column) => column === 0)) {
    Logger.log(
      "Error: One or more required headers were not found in the source sheet: " +
        REQUIRED_HEADERS.join(", ")
    );
    return;
  }

  const editedCell = e.range;

  // 3. TRIGGER CHECK: Check if the edit is in the Status column and the value is 'Sold'
  if (
    editedCell.getColumn() !== statusColumn ||
    editedCell.getValue() !== STATUS_VALUE_TRIGGER
  ) {
    Logger.log(
      "Exiting: Edit did not meet transfer criteria (Column or Value mismatch)."
    );
    return;
  }

  const row = editedCell.getRow();
  const destinationSheet = e.source.getSheetByName(destinationSheetName);

  Logger.log(
    `Trigger successful. Processing row ${row} for transfer to ${destinationSheetName}`
  );

  // --- RETRIEVE SOURCE VALUES ---
  // Retrieve all source values using the dynamic indices
  const carIdEntryDateValue = sheet
    .getRange(row, carIdEntryDateColumn)
    .getValue();
  const purchaseLineValue = sheet.getRange(row, purchaseLineColumn).getValue();
  const entryDateValue = sheet.getRange(row, entryDateColumn).getValue();
  const licensePlateValue = sheet.getRange(row, licensePlateColumn).getValue();
  const makeValue = sheet.getRange(row, makeColumn).getValue();
  const modelValue = sheet.getRange(row, modelColumn).getValue();
  const colorValue = sheet.getRange(row, colorColumn).getValue();
  const yearValue = sheet.getRange(row, yearColumn).getValue();
  const mileageValue = sheet.getRange(row, mileageColumn).getValue();
  const sellingPriceValue = sheet.getRange(row, sellingPriceColumn).getValue();
  const campaignValue = sheet.getRange(row, campaignColumn).getValue();
  const comSellValue = sheet.getRange(row, comSellColumn).getValue();
  const customerPhotoValue = sheet
    .getRange(row, customerPhotoColumn)
    .getValue();
  const costMileageCheckValue = sheet
    .getRange(row, costMileageCheckColumn)
    .getValue();
  const inspectionCheckValue = sheet
    .getRange(row, inspectionCheckColumn)
    .getValue();

  Logger.log(
    `Retrieved Key Values: Car ID/Date=${carIdEntryDateValue}, License Plate=${licensePlateValue}`
  );

  // --- DESTINATION MAPPING ---
  // Maps the retrieved source values to their target header names in the destination sheet.
  const dataMapping = [
    { destHeader: "รหัสรถ/วันซื้อเข้า", sourceValue: carIdEntryDateValue },
    { destHeader: "สายซื้อเข้า", sourceValue: purchaseLineValue },
    { destHeader: "วันที่รถเข้า", sourceValue: entryDateValue },
    { destHeader: "ทะเบียนรถ", sourceValue: licensePlateValue },
    { destHeader: "ยี่ห้อรถ", sourceValue: makeValue },
    { destHeader: "รุ่นรถ", sourceValue: modelValue },
    { destHeader: "สี", sourceValue: colorValue },
    { destHeader: "ปี", sourceValue: yearValue },
    { destHeader: "ไมล์", sourceValue: mileageValue },
    { destHeader: "ราคาตั้ง", sourceValue: sellingPriceValue },
    { destHeader: "แคมเปญหลัก", sourceValue: campaignValue },
    { destHeader: "ค่าคอม", sourceValue: comSellValue },
    { destHeader: "ลิ้งรูปรถ", sourceValue: customerPhotoValue },
    { destHeader: "ประวัติศูนย์", sourceValue: costMileageCheckValue },
    { destHeader: "ผลตรวจ Goo", sourceValue: inspectionCheckValue },
  ];

  const destinationHeaders = dataMapping.map((item) => item.destHeader);
  const destinationColumnIndices = getColumnIndicesByHeaders(
    destinationSheet,
    destinationHeaders,
    1
  );

  // Initialize empty row array (e.g., 30 columns wide)
  let rowData = createEmptyRowArray(DESTINATION_TOTAL_COLUMNS);
  let missingDestColumns = false;

  // 4. BUILD SPARSE ROW DATA
  for (let i = 0; i < destinationColumnIndices.length; i++) {
    const destColIndex = destinationColumnIndices[i];

    if (destColIndex === 0) {
      Logger.log(
        `Warning: Destination column '${dataMapping[i].destHeader}' not found.`
      );
      missingDestColumns = true;
      continue;
    }

    // Place the source value into the correct 0-based array index (Column Index - 1)
    rowData[destColIndex - 1] = dataMapping[i].sourceValue;
  }

  if (missingDestColumns) {
    Logger.log(
      "Warning: Some destination columns were not found. Data copied partially."
    );
  }

  // --- UNIQUE KEY CHECK SETUP ---
  // Using two fields (Car ID/Entry Date and License Plate) as the composite key

  const uniqueColumnsToCheck = destinationColumnIndices;
  const uniqueValuesToCheck = dataMapping.map((item) => item.sourceValue);

  // 5. CHECK FOR DUPLICATES AND APPEND
  if (
    !isCompositeKeyPresent(
      destinationSheet,
      uniqueValuesToCheck,
      uniqueColumnsToCheck
    )
  ) {
    // Append if the row is NOT a duplicate
    destinationSheet.appendRow(rowData);
    Logger.log(`SUCCESS: Row appended to ${destinationSheetName}.`);
  } else {
    Logger.log(
      `Row for ${carIdEntryDateValue}/${licensePlateValue} already exists in destination. Skipping copy.`
    );
  }

  // 6. DELETE SOURCE ROW
  sheet.deleteRow(row);
  Logger.log(`SUCCESS: Source row ${row} deleted.`);
}
