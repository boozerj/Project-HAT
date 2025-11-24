/**
 * USASpending Business Development Dashboard
 * Google Apps Script Backend
 * 
 * This script reads processed USASpending data from Google Drive
 * and serves it to a web dashboard with filtering capabilities.
 */

// Configuration
const CONFIG = {
  // Sheet name where query.gs imports the CSV data
  DATA_SHEET_NAME: 'usaspending_query'
};

/**
 * Serve the HTML dashboard
 */
function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Dashboard');
  return template.evaluate()
    .setTitle('USASpending Business Development Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Include HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Get the data sheet (populated by query.gs)
 */
function getDataSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.DATA_SHEET_NAME);

    if (!sheet) {
      Logger.log('Data sheet not found: ' + CONFIG.DATA_SHEET_NAME);
      return null;
    }

    return sheet;
  } catch (error) {
    Logger.log('Error getting data sheet: ' + error);
    return null;
  }
}

/**
 * Convert boolean string values
 */
function convertBoolean(value) {
  if (value === 't' || value === 'T' || value === 'true' || value === 'True' || value === true || value === 'TRUE') {
    return true;
  }
  if (value === 'f' || value === 'F' || value === 'false' || value === 'False' || value === false || value === 'FALSE') {
    return false;
  }
  return value;
}

/**
 * Load and process data from the sheet (populated by query.gs)
 * Limits to first 10,000 rows to avoid size limits
 */
function loadDashboardData() {
  try {
    Logger.log('Starting loadDashboardData...');

    const sheet = getDataSheet();

    if (!sheet) {
      Logger.log('Sheet not found');
      return {
        success: false,
        error: 'Data sheet "' + CONFIG.DATA_SHEET_NAME + '" not found. Run query.gs to import data first.',
        data: []
      };
    }

    Logger.log('Sheet found: ' + sheet.getName());

    // Get all data from sheet
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();

    Logger.log('Sheet dimensions: ' + lastRow + ' rows, ' + lastCol + ' columns');

    if (lastRow === 0 || lastCol === 0) {
      return {
        success: false,
        error: 'Data sheet is empty. Run query.gs to import data first.',
        data: []
      };
    }

    if (lastRow === 1) {
      return {
        success: false,
        error: 'Data sheet only has headers, no data rows. Please import data.',
        data: []
      };
    }

    // Limit to 10,000 rows to avoid size limits (header + 10k data rows)
    const MAX_ROWS = 10001; // 1 header + 10,000 data rows
    const rowsToRead = Math.min(lastRow, MAX_ROWS);

    Logger.log('Reading first ' + rowsToRead + ' rows (including header)...');
    const rows = sheet.getRange(1, 1, rowsToRead, lastCol).getValues();
    Logger.log('Data read successfully, processing...');

    // Get header row
    const headers = rows[0];
    Logger.log('Headers: ' + headers.slice(0, 5).join(', ') + '...');

    // Process data rows
    const processedData = [];

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];

      // Skip empty rows
      if (row.every(cell => cell === '' || cell === null)) {
        continue;
      }

      // Create data object using headers
      const dataRow = {};

      for (let j = 0; j < headers.length; j++) {
        let header = headers[j];
        let value = row[j];

        // Handle null/undefined
        if (value === null || value === undefined) {
          value = '';
        }

        // Rename PIID to Award PIID
        if (header === 'PIID') {
          header = 'Award PIID';
        }

        // Format dates (remove time, keep MM/DD/YYYY)
        if (header === 'Performance End Date' || header === 'Performance Start Date') {
          if (value instanceof Date) {
            value = Utilities.formatDate(value, Session.getScriptTimeZone(), 'MM/dd/yyyy');
          } else if (value && value.toString().includes(':')) {
            // Has time component, extract just the date
            const dateStr = value.toString().split(' ')[0];
            try {
              const date = new Date(dateStr);
              if (!isNaN(date.getTime())) {
                value = Utilities.formatDate(date, Session.getScriptTimeZone(), 'MM/dd/yyyy');
              }
            } catch (e) {
              // Keep original value if parsing fails
            }
          }
        }

        // Convert to string for consistency
        value = String(value);

        // Convert boolean columns
        const booleanColumns = ['US Local Government', 'City Local Government', 'County Local Government'];
        if (booleanColumns.includes(header)) {
          value = convertBoolean(value);
        }

        dataRow[header] = value;
      }

      // Calculate expiration category
      const endDate = dataRow['Performance End Date'];
      if (endDate && endDate !== '') {
        try {
          const end = new Date(endDate);
          const today = new Date();
          const daysUntilExpiration = Math.floor((end - today) / (1000 * 60 * 60 * 24));

          if (daysUntilExpiration <= 30 && daysUntilExpiration >= 0) {
            dataRow['Expiration Status'] = 'Expiring';
          } else if (daysUntilExpiration <= 365 && daysUntilExpiration > 30) {
            dataRow['Expiration Status'] = '1 Year Exp';
          } else if (daysUntilExpiration <= 730 && daysUntilExpiration > 365) {
            dataRow['Expiration Status'] = '2 Year Exp';
          } else if (daysUntilExpiration < 0) {
            dataRow['Expiration Status'] = 'Expired';
          } else {
            dataRow['Expiration Status'] = '2+ Years';
          }
        } catch (e) {
          dataRow['Expiration Status'] = 'Unknown';
        }
      } else {
        dataRow['Expiration Status'] = 'Unknown';
      }

      processedData.push(dataRow);
    }

    // Get metadata for last updated info
    const metadataSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Import_Metadata');
    let lastUpdated = new Date().toISOString();
    let fileName = 'Unknown';

    if (metadataSheet) {
      try {
        const lastImport = metadataSheet.getRange('B1').getValue();
        const sourceFile = metadataSheet.getRange('B2').getValue();
        if (lastImport) lastUpdated = new Date(lastImport).toISOString();
        if (sourceFile) fileName = String(sourceFile);
      } catch (e) {
        Logger.log('Could not read metadata: ' + e);
      }
    }

    Logger.log('Processed ' + processedData.length + ' data rows');

    const result = {
      success: true,
      fileName: fileName,
      lastUpdated: lastUpdated,
      recordCount: processedData.length,
      totalRows: lastRow - 1, // Exclude header
      isLimited: lastRow > MAX_ROWS,
      data: processedData
    };

    Logger.log('Returning result with ' + result.data.length + ' records');
    return result;

  } catch (error) {
    Logger.log('ERROR in loadDashboardData: ' + error);
    Logger.log('Error stack: ' + error.stack);
    return {
      success: false,
      error: 'Error loading data: ' + error.toString() + '. Check Apps Script logs for details.',
      data: []
    };
  }
}

/**
 * Test function to verify data loading works
 */
function testLoadData() {
  const result = loadDashboardData();
  Logger.log('Test result: ' + JSON.stringify({
    success: result.success,
    recordCount: result.recordCount,
    hasData: result.data && result.data.length > 0,
    firstRecord: result.data && result.data.length > 0 ? result.data[0] : null
  }));
  return result;
}
/** 
 * added
 */
function parseNumber(value) {
  if (typeof value === 'number') return value;
  if (!value) return 0;
  const cleaned = String(value).replace(/[^0-9.\-]/g, '');
  const num = Number(cleaned);
  return isNaN(num) ? 0 : num;
}

/**
 * Get dashboard statistics
 */
function getDashboardStats() {
  const result = loadDashboardData();
  if (!result.success) {
    return {
      success: false,
      error: result.error || 'Failed to load data for stats.'
    };
  }

  const data = result.data || [];
  const VALUE_FIELD = 'Potential Total Value';
  const AGENCY_FIELD = 'Awarding Agency';
  const NAICS_FIELD = 'NAICS Code';

  let totalValue = 0;
  const agencyCounts = {};
  const naicsCounts = {};

  data.forEach(row => {
    const val = parseNumber(row[VALUE_FIELD]);
    totalValue += val;

    const agency = row[AGENCY_FIELD] || 'Unknown';
    const naics = row[NAICS_FIELD] || 'Unknown';

    agencyCounts[agency] = (agencyCounts[agency] || 0) + 1;
    naicsCounts[naics] = (naicsCounts[naics] || 0) + 1;
  });

  const totalRecords = data.length;
  const avgValue = totalRecords > 0 ? totalValue / totalRecords : 0;
  const agencies = Object.keys(agencyCounts).length;

  return {
    success: true,
    stats: {
      totalRecords: totalRecords,
      totalValue: totalValue,
      avgValue: avgValue,
      agencies: agencies,
      topAgencies: agencyCounts,
      topNAICS: naicsCounts
    },
    fileName: result.fileName,
    lastUpdated: result.lastUpdated
  };
}


/**
 * Search and filter data
 */
/**
 * Server-side search and filter for dashboard data with pagination
 *
 * @param {Object} filters
 * @param {string} [filters.text]        - Free text to search across all fields
 * @param {string} [filters.agency]      - Exact Awarding Agency match
 * @param {string} [filters.naics]       - Exact NAICS Code match
 * @param {number} [filters.minValue]    - Minimum Potential Total Value
 * @param {string} [filters.expiration]  - Expiration Status bucket
 *                                        (Expiring, 1 Year Exp, 2 Year Exp, 2+ Years, Expired)
 * @param {number} [filters.page]       - 1-based page index
 * @param {number} [filters.pageSize]   - number of rows per page
 */

function searchData(filters) {
  const result = loadDashboardData();

  if (!result.success) {
    return {
      success: false,
      error: result.error || 'Failed to load data for search.',
      data: [],
      recordCount: 0,
      totalRows: 0,
      isLimited: false,
      page: 1,
      pageSize: 0,
      hasMore: false
    };
  }

  const data = result.data || [];

  filters = filters || {};
  const text = filters.text ? String(filters.text).toLowerCase().trim() : '';
  const agencyFilter = filters.agency ? String(filters.agency).toLowerCase().trim() : '';
  const naicsFilter = filters.naics ? String(filters.naics).toLowerCase().trim() : '';
  const minValue = filters.minValue ? Number(filters.minValue) : 0;
  const expirationFilter = filters.expiration ? String(filters.expiration).toLowerCase().trim() : '';

  // Pagination defaults
  const page = filters.page && filters.page > 0 ? Math.floor(filters.page) : 1;
  const pageSize = filters.pageSize && filters.pageSize > 0 ? Math.floor(filters.pageSize) : 50;

  const VALUE_FIELD = 'Potential Total Value';

  const filtered = data.filter(function(row) {
    // Text search
    if (text) {
      const rowText = Object.values(row)
        .map(v => (v == null ? '' : String(v).toLowerCase()))
        .join(' ');
      if (rowText.indexOf(text) === -1) return false;
    }

    // Agency
    if (agencyFilter) {
      const agency = (row['Awarding Agency'] || '').toLowerCase();
      if (agency !== agencyFilter) return false;
    }

    // NAICS
    if (naicsFilter) {
      const naics = (row['NAICS Code'] || '').toLowerCase();
      if (naics !== naicsFilter) return false;
    }

    // Minimum value
    if (minValue && minValue > 0) {
      const val = parseNumber(row[VALUE_FIELD]);
      if (val < minValue) return false;
    }

    // Expiration Status
    if (expirationFilter) {
      const status = (row['Expiration Status'] || '').toLowerCase();
      if (status !== expirationFilter) return false;
    }

    return true;
  });

  const totalRows = filtered.length;
  const startIndex = (page - 1) * pageSize;
  const endIndex = Math.min(startIndex + pageSize, totalRows);
  const pageData = filtered.slice(startIndex, endIndex);

  return {
    success: true,
    data: pageData,
    recordCount: pageData.length,
    totalRows: totalRows,
    isLimited: result.isLimited || false,
    page: page,
    pageSize: pageSize,
    hasMore: endIndex < totalRows
  };
}
/**
 * Properties Service Addition
 */

    function saveUserColumns(columns) {
      try {
        PropertiesService.getUserProperties().setProperty('VISIBLE_COLUMNS', JSON.stringify(columns));
        return {success: true};
      } catch (err) {
        return {success: false, error: err.toString() };
      }
      }
    
    function loadUserColumns() {
      try {
        const stored = PropertiesService.getUserProperties().getProperty('VISIBLE_COLUMNS');
        return {
          success: true,
          columns: stored ? JSON.parse(stored) : null
        };
        }catch (err) {
          return {success: false, error: err.toString()};
        }
      }
  

/** 
 * Test Debug For Search Data
 */

function testSearchData() {
  var result = searchData({
    text: '',
    agency: '',
    naics: '',
    minValue: 0,
    expiration: ''
  });

  Logger.log(JSON.stringify({
    success: result.success,
    recordCount: result.recordCount,
    sample: result.data && result.data[0]
  }, null, 2));
}

/**
 * Export filtered data
 */
function exportToSheet(data, sheetName) {
  try {
    const ss = SpreadsheetApp.create(sheetName || 'USASpending Export');
    const sheet = ss.getActiveSheet();

    if (data.length === 0) {
      return {
        success: false,
        error: 'No data to export'
      };
    }

    // Write headers
    const headers = Object.keys(data[0]);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);

    // Write data
    const values = data.map(row => headers.map(header => row[header]));
    sheet.getRange(2, 1, values.length, headers.length).setValues(values);

    // Format
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);

    return {
      success: true,
      url: ss.getUrl(),
      sheetId: ss.getId()
    };

  } catch (error) {
    return {
      success: false,
      error: error.toString()
    };
  }
}