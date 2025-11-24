/**
 * Query.gs - Import CSV data from Google Drive into Sheet
 * This script pulls the latest CSV file from Drive and populates the "usaspending_query" sheet
 */

// Configuration - Update these with your actual values
const DRIVE_FOLDER_ID = '1IQEQaqLGQuGPDx5dSCkBdyyFetEEwjA3'; // The folder where CSV files are uploaded
const SHEET_NAME = 'usaspending_query';

/**
 * Import the latest CSV file from Drive into the sheet
 * OPTIMIZED VERSION: Handles large files with batching to prevent timeout
 */
function importLatestCSV() {
  try {
    Logger.log('Starting CSV import...');

    // Get the Drive folder
    const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);

    // Find the latest CSV file (by modified date)
    const files = folder.getFilesByType(MimeType.CSV);
    let latestFile = null;
    let latestDate = null;

    while (files.hasNext()) {
      const file = files.next();
      const fileName = file.getName();

      // Look for files matching pattern: usaspending_dashboard_YYYYMMDD.csv or non_47qf_dashboard_*.csv
      if ((fileName.startsWith('usaspending_dashboard_') || fileName.startsWith('non_47qf_dashboard_'))
        && fileName.endsWith('.csv')) {
        const fileDate = file.getLastUpdated();
        if (!latestDate || fileDate > latestDate) {
          latestDate = fileDate;
          latestFile = file;
        }
      }
    }

    if (!latestFile) {
      throw new Error('No CSV files found in Drive folder');
    }

    Logger.log('Found latest file: ' + latestFile.getName());

    // Idempotency: skip re-importing the same file
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const metadataSheet = getOrCreateMetadataSheet();

    let lastImportedFileName = '';
    try {
     lastImportedFileName = metadataSheet.getRange('B2').getValue(); // Source File
      } catch (e) {
     Logger.log('No previous metadata found, proceeding with import.');
    }

    if (lastImportedFileName && lastImportedFileName === latestFile.getName()) {
      Logger.log('Latest file already imported, skipping re-import: ' + lastImportedFileName);

      // Optional: show non-blocking UI notice when run manually
     try {
        SpreadsheetApp.getUi().alert(
      'Import Skipped',
      'The latest file "' + latestFile.getName() + '" has already been imported. No changes made.',
      SpreadsheetApp.getUi().ButtonSet.OK
       );
     } catch (uiError) {
    Logger.log('UI not available (trigger mode): ' + uiError.toString());
     }

      return {
      success: true,
      skipped: true,
      rowCount: metadataSheet.getRange('B3').getValue(),
      fileName: latestFile.getName()
     };
    }


    // Check file size
    const fileSize = latestFile.getSize();
    const fileSizeMB = fileSize / (1024 * 1024);
    Logger.log('File size: ' + fileSizeMB.toFixed(1) + ' MB');

    if (fileSizeMB > 50) {
      throw new Error('File too large (' + fileSizeMB.toFixed(1) + ' MB). Please use a file under 50MB. Use --max-rows 50000 in Python to reduce size.');
    }

    // Parse CSV content
    Logger.log('Parsing CSV content...');
    const csvContent = latestFile.getBlob().getDataAsString();
    const csvData = Utilities.parseCsv(csvContent);

    if (csvData.length === 0) {
      throw new Error('CSV file is empty');
    }

    Logger.log('Parsed ' + csvData.length + ' rows');

    // Get or create the sheet
    let sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      Logger.log('Created new sheet: ' + SHEET_NAME);
    } else {
      // Clear existing data
      sheet.clear(); 
      Logger.log('Cleared existing data from sheet.');
    }

    // OPTIMIZATION: Write data in batches to prevent timeout
    const BATCH_SIZE = 10000; // Write 10,000 rows at a time
    const totalRows = csvData.length;
    const numBatches = Math.ceil(totalRows / BATCH_SIZE);

    Logger.log('Writing data in ' + numBatches + ' batches...');

    for (let batchNum = 0; batchNum < numBatches; batchNum++) {
      const startRow = batchNum * BATCH_SIZE;
      const endRow = Math.min(startRow + BATCH_SIZE, totalRows);
      const batchData = csvData.slice(startRow, endRow);

      // Write batch to sheet
      sheet.getRange(startRow + 1, 1, batchData.length, csvData[0].length).setValues(batchData);

      Logger.log('Batch ' + (batchNum + 1) + '/' + numBatches + ': Wrote rows ' + (startRow + 1) + '-' + endRow);

      // Flush changes to prevent memory issues
      SpreadsheetApp.flush();
    }

    // Format header row
    Logger.log('Formatting header row...');
    const headerRange = sheet.getRange(1, 1, 1, csvData[0].length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#4285f4');
    headerRange.setFontColor('#ffffff');

    // Freeze header row
    sheet.setFrozenRows(1);

    // Auto-resize columns (only first 10 to save time)
    Logger.log('Auto-resizing columns...');
    const columnsToResize = Math.min(10, csvData[0].length);
    for (let i = 1; i <= columnsToResize; i++) {
      sheet.autoResizeColumn(i);
    }

    // Add metadata
    metadataSheet.getRange('A1').setValue('Last Import');
    metadataSheet.getRange('B1').setValue(new Date());
    metadataSheet.getRange('A2').setValue('Source File');
    metadataSheet.getRange('B2').setValue(latestFile.getName());
    metadataSheet.getRange('A3').setValue('Row Count');
    metadataSheet.getRange('B3').setValue(csvData.length - 1); // Exclude header
    metadataSheet.getRange('A4').setValue('File Size (MB)');
    metadataSheet.getRange('B4').setValue(fileSizeMB.toFixed(1));

    Logger.log('Import completed successfully. Rows imported: ' + (csvData.length - 1));

    // Try to show UI alert (only works when run manually, not from trigger)
    try {
      SpreadsheetApp.getUi().alert(
        'Import Complete',
        'Successfully imported ' + (csvData.length - 1) + ' rows from ' + latestFile.getName() +
        '\nFile size: ' + fileSizeMB.toFixed(1) + ' MB',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (uiError) {
      // UI not available (running from trigger), just log
      Logger.log('UI not available (trigger mode): ' + uiError.toString());
    }

    return {
      success: true,
      rowCount: csvData.length - 1,
      fileName: latestFile.getName(),
      fileSizeMB: fileSizeMB
    };

  } catch (error) {
    Logger.log('Error importing CSV: ' + error.toString());

    // Try to show UI alert (only works when run manually)
    try {
      SpreadsheetApp.getUi().alert(
        'Import Failed',
        'Error: ' + error.toString(),
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    } catch (uiError) {
      // UI not available (running from trigger), just log
      Logger.log('UI not available (trigger mode): ' + uiError.toString());
    }

    throw error;
  }
}

/**
 * Get or create metadata sheet for tracking imports
 */
function getOrCreateMetadataSheet() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Import_Metadata');

  if (!sheet) {
    sheet = ss.insertSheet('Import_Metadata');
    sheet.getRange('A1:B1').setFontWeight('bold');
  }

  return sheet;
}

/**
 * Create a time-based trigger to auto-import daily
 * Run this once to set up automatic imports
 */
function createDailyImportTrigger() {
  // Delete existing triggers that reference ANY variation of importLatestCSV
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction().toLowerCase() === 'importlatestcsv') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Create new trigger - runs daily at 6 AM
  ScriptApp.newTrigger('importLatestCSV')
    .timeBased()
    .atHour(6)
    .everyDays(1)
    .create();

  Logger.log('Daily import trigger created');
  SpreadsheetApp.getUi().alert(
    'Trigger Created',
    'CSV will be automatically imported daily at 6 AM',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Remove the daily import trigger
 */
function removeDailyImportTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  let count = 0;

  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction().toLowerCase() === 'importlatestcsv') {
      ScriptApp.deleteTrigger(trigger);
      count++;
    }
  });

  Logger.log('Removed ' + count + ' trigger(s)');
  SpreadsheetApp.getUi().alert(
    'Trigger Removed',
    'Removed ' + count + ' daily import trigger(s)',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}


/**
 * Add menu items to Google Sheets UI
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('USASpending Data')
    .addItem('Import Latest CSV', 'importLatestCSV')
    .addSeparator()
    .addItem('Setup Daily Auto-Import', 'createDailyImportTrigger')
    .addItem('Remove Auto-Import', 'removeDailyImportTrigger')
    .addToUi();
}
