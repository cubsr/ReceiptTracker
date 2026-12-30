const debugFlag = false; // true adds a menu of test tools that write fake data to the real sheet
/**
 * Creates custom menu in Google Sheets
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Manage Transactions')
    .addItem('Add Manual Entries to Sheet', 'applyManualEntries')
    .addItem('Add Categories from Code', 'regenerateSheetCategories')
    .addToUi();
  ui.createMenu('Receipt Tracking')
    .addItem('Initialize Spreadsheet', 'initializeSpreadsheet')
    .addItem('Add Profit Table', 'addProfitTable')
    .addItem('Add Net Results Table', 'addNetResultsTable')
    .addItem('Add Manual Entries Log (Migration)', 'addManualEntriesLogToSheet')
    .addItem('Switch Totals to Formulas', 'switchTotalsToFormulas')
    .addItem('Create Receipts Folder', 'createReceiptsFolderAndGetId')
    .addToUi();
  if (!debugFlag) {return;}
  ui.createMenu('Receipt Tracking Tests')
    .addItem('Populate Test Data', 'populateTestData')
    .addItem('Show Valid Categories', 'showValidCategories')
    .addItem('Test Dynamic Categories', 'testDynamicCategories')
    .addToUi();
}

// CATEGORIES, CATEGORY_ALIASES → Config
// API_KEY_USERS, RECEIPTS_FOLDER_ID → Script Properties (Project Settings)

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June',
                'July', 'August', 'September', 'October', 'November', 'December'];

const MANUAL_LOG_START_COL = 9; // Column I — manual entries log (to the right of the transaction log)

const APPLIED_COLOR = '#b7e1cd'; // marks manual entries already added to a stored total

const LOCK_WAIT_MS = 30000; // how long a write waits for another receipt or menu action to finish

/**
 * Returns the API key → user name map from Script Properties, stored as JSON
 * like {"a-long-random-key": "Levi"}. Throws if it is missing or malformed.
 */
function getApiKeyUsers() {
  const raw = PropertiesService.getScriptProperties().getProperty('API_KEY_USERS');
  if (!raw) {
    throw new Error('API_KEY_USERS is not set in Script Properties.');
  }
  try {
    return JSON.parse(raw);
  } catch (e) {
    throw new Error('API_KEY_USERS in Script Properties is not valid JSON.');
  }
}

/**
 * Returns the user name for an API key, or null if the key isn't valid.
 */
function getUserForApiKey(apiKey) {
  const users = getApiKeyUsers();
  // Own properties only: users['constructor'] would match a built-in and pass
  return Object.prototype.hasOwnProperty.call(users, apiKey) ? users[apiKey] : null;
}

/**
 * Parses a receipt date in the script timezone. new Date('YYYY-MM-DD') would
 * parse it as UTC, which lands on the previous day in US timezones.
 * Handles both 'YYYY-MM-DD' and full ISO date strings.
 */
function parseReceiptDate(dateString) {
  if (dateString.includes('T')) {
    return new Date(dateString);
  }
  const parts = dateString.split('-');
  return new Date(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2]));
}

/**
 * Returns the expense categories in the summary header (row 2), in column order
 * from column B. Stops at TOTAL because the profit and net tables share row 2
 * and have their own "Other" and "TOTAL" columns.
 */
function getExpenseCategories(sheet) {
  const headers = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
  const totalIndex = headers.indexOf('TOTAL');
  return headers.slice(1, totalIndex === -1 ? headers.length : totalIndex);
}

/**
 * Returns the 1-based column of the expense table's TOTAL. This moves right when
 * categories are added from receipts, so it can't be derived from CATEGORIES.
 */
function getExpenseTotalColumn(sheet) {
  return getExpenseCategories(sheet).length + 2;
}

/**
 * Runs a menu action while holding the script lock, so it can't overwrite a
 * receipt that is being saved. Returns false if the lock wasn't available.
 */
function runWithLock(ui, action) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_WAIT_MS)) {
    ui.alert('Busy', 'A receipt is being saved. Please try again in a moment.', ui.ButtonSet.OK);
    return false;
  }
  try {
    action();
    SpreadsheetApp.flush(); // commit before the next writer reads
  } finally {
    lock.releaseLock();
  }
  return true;
}

/**
 * Main function - accepts photo as base64 string
 * Params:
 * date, category, amount, apiKey, photosBase64
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const params = JSON.parse(e.postData.contents);
    
    // SECURITY CHECK: Verify API key
    let userName;
    try {
      userName = getUserForApiKey(params.apiKey);
    } catch (error) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Receipt tracker is not set up: ' + error.message
      })).setMimeType(ContentService.MimeType.JSON);
    }
    if (!userName) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Invalid or missing API key. Please check your shortcut configuration.'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // Validate required fields
    if (!params.date || !params.category || !params.amount) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Missing required fields: date, category, amount'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    const date = parseReceiptDate(params.date);
    if (isNaN(date.getTime())) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Date must be in yyyy-mm-dd format'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // Normalize and validate category
    const inputCategory = params.category.toLowerCase().trim();
    let category;
    
    // Check if input is an alias first
    if (CATEGORY_ALIASES[inputCategory]) {
      category = CATEGORY_ALIASES[inputCategory];
    } 
    // Check if input matches a category exactly (case-insensitive)
    else {
      const matchedCategory = CATEGORIES.find(cat => cat.toLowerCase() === inputCategory);
      if (matchedCategory) {
        category = matchedCategory;
      } else {
        // Dynamic category - use the input as-is (capitalize first letter of each word)
        category = params.category.split(' ').map(word => 
          word.charAt(0).toUpperCase() + word.slice(1).toLowerCase()
        ).join(' ');
      }
    }
    
    // Sanitize and validate amount
    const sanitizedAmount = params.amount.toString().replace(/[$,\s]/g, ''); // Remove $, commas, and spaces
    const amount = parseFloat(sanitizedAmount);
    if (isNaN(amount) || amount < 0) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Amount must be a valid positive number'
      })).setMimeType(ContentService.MimeType.JSON);
    }
    
    // Upload photos before taking the lock, so a slow upload doesn't hold up other receipts
    const photos = Array.isArray(params.photosBase64) && params.photosBase64.length > 0
      ? params.photosBase64
      : (params.photoBase64 ? [params.photoBase64] : []); // Backward compatibility - single photo
    let fileLinks = [];
    if (photos.length > 0) {
      try {
        fileLinks = uploadPhotosToDrive(photos, date, category);
      } catch (error) {
        return ContentService.createTextOutput(JSON.stringify({
          success: false,
          error: 'Failed to upload photos: ' + error.toString()
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    
    // One receipt at a time from here: two at once would pick the same empty row
    if (!lock.tryLock(LOCK_WAIT_MS)) {
      return ContentService.createTextOutput(JSON.stringify({
        success: false,
        error: 'Another receipt is being saved. Please try again in a moment.'
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // Add to spreadsheet
    const result = addReceipt(
      params.date,
      category,
      amount,
      fileLinks,
      userName
    );
    SpreadsheetApp.flush(); // commit before the lock is released
    
    // Create user-friendly success message
    const month = MONTHS[date.getMonth()];
    const year = date.getFullYear();
    const friendlyDate = `${month} ${date.getDate()}, ${year}`;
    
    const photoCount = fileLinks.length;
    const successMessage = `✅ Receipt added successfully!\n\n` +
      `📅 Date: ${friendlyDate}\n` +
      `🏷️ Category: ${category}\n` +
      `💰 Amount: $${amount}\n` +
      `👤 Added by: ${userName}` +
      (photoCount > 0 ? `\n📎 ${photoCount} photo${photoCount > 1 ? 's' : ''} saved to Drive` : '');
    
    return ContentService.createTextOutput(JSON.stringify({
      success: true,
      message: successMessage,
      fileLinks: fileLinks,
      fileLink: fileLinks.length > 0 ? fileLinks[0] : '', // Backward compatibility
      summary: {
        date: friendlyDate,
        category: category,
        amount: `$${amount}`,
        user: userName,
        photoCount: photoCount,
        hasPhotos: photoCount > 0
      }
    })).setMimeType(ContentService.MimeType.JSON);
    
  } catch (error) {
    Logger.log('Error in doPost: ' + error.toString());
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      error: 'Something went wrong. Please try again.'
    })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock(); // no effect if the lock was never acquired
  }
}

/**
 * Uploads photos to the month's Drive folder and returns their links. Photos
 * have the same sharing as the Receipts folder.
 */
function uploadPhotosToDrive(photosBase64, date, category) {
  const folder = getMonthFolder(date);
  const timestamp = Utilities.formatDate(date, 'America/Chicago', 'yyyy-MM-dd_HH-mm-ss');
  
  return photosBase64.map((base64Data, index) => {
    try {
      const suffix = index > 0 ? `_${index + 1}` : '';
      const blob = Utilities.newBlob(
        Utilities.base64Decode(base64Data),
        'image/jpeg',
        `receipt_${category}_${timestamp}${suffix}.jpg`
      );
      return folder.createFile(blob).getUrl();
    } catch (error) {
      Logger.log(`Error uploading photo ${index + 1}: ${error.toString()}`);
      throw new Error(`Failed to upload photo ${index + 1}: ${error.toString()}`);
    }
  });
}

/**
 * Returns the Receipts/year/month folder for a date. Folder IDs are remembered
 * in Script Properties, because finding folders by name is slow.
 */
function getMonthFolder(date) {
  const key = `${date.getFullYear()}-${date.getMonth() + 1}`;
  const properties = PropertiesService.getScriptProperties();
  
  // Remembered IDs only apply to the Receipts folder they were found in
  const readSaved = () => {
    const { RECEIPTS_FOLDER_ID: rootId, MONTH_FOLDER_IDS: json } = properties.getProperties();
    const saved = JSON.parse(json || '{}');
    return { rootId, months: rootId && saved.root === rootId ? saved.months : {} };
  };
  
  const savedId = readSaved().months[key];
  if (savedId) {
    try {
      return DriveApp.getFolderById(savedId);
    } catch (e) {
      Logger.log(`Saved folder for ${key} can't be opened, looking it up again`);
    }
  }
  
  // Lock so two uploads can't both create the same folder
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(LOCK_WAIT_MS)) {
    throw new Error('Another receipt is being saved. Please try again in a moment.');
  }
  try {
    let { rootId, months } = readSaved();
    let rootFolder;
    let remember = true;
    if (!rootId) {
      // First upload: create the folder and remember it for later uploads
      rootFolder = DriveApp.createFolder('Receipts');
      rootId = rootFolder.getId();
      properties.setProperty('RECEIPTS_FOLDER_ID', rootId);
    } else {
      try {
        rootFolder = DriveApp.getFolderById(rootId);
      } catch (e) {
        // Saved ID can't be opened. Keep it, since the failure may be temporary
        rootFolder = DriveApp.createFolder('Receipts');
        remember = false;
        Logger.log('Could not open RECEIPTS_FOLDER_ID. Created Receipts folder. ID: ' + rootFolder.getId());
      }
    }
    
    const yearFolder = getOrCreateFolder(rootFolder, date.getFullYear().toString());
    const monthFolder = getOrCreateFolder(yearFolder, MONTHS[date.getMonth()]);
    if (remember) {
      months[key] = monthFolder.getId();
      properties.setProperty('MONTH_FOLDER_IDS', JSON.stringify({ root: rootId, months }));
    }
    return monthFolder;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Helper function to get or create a folder
 */
function getOrCreateFolder(parentFolder, folderName) {
  const folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  } else {
    return parentFolder.createFolder(folderName);
  }
}

/**
 * Add receipt to spreadsheet
 */
function addReceipt(dateString, category, amount, fileLinks, userName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  const date = parseReceiptDate(dateString);
  const year = date.getFullYear();
  const month = MONTHS[date.getMonth()];
  
  // Get or create the year's sheet
  let sheet = ss.getSheetByName(year.toString());
  if (!sheet) {
    sheet = createYearSheet(ss, year);
  }
  
  const categoryCol = findOrAddCategoryColumn(sheet, category);

  // Formula totals update themselves. A sheet that hasn't been switched to
  // formulas needs its stored total updated here. Read it before writing to the
  // log: a read after a write makes the script wait for the sheet to catch up.
  const totalCell = sheet.getRange(3 + date.getMonth(), categoryCol);
  const isStoredTotal = !isFormulaTotal(totalCell);
  const storedTotal = isStoredTotal ? totalCell.getValue() || 0 : 0;

  addTransaction(sheet, date, month, category, amount, fileLinks, userName);
  if (isStoredTotal) {
    totalCell.setValue(storedTotal + amount);
  }

  return `Receipt logged: ${category} - $${amount} for ${month} ${year}`;
}

/**
 * Returns the column of a category in the summary table, adding the column if
 * needed. Throws if the category is new and the sheet is for a past year.
 */
function findOrAddCategoryColumn(sheet, category) {
  // Ignore case, as SUMIFS does: separate "ATM Fees" and "Atm Fees" columns
  // would each count the receipts of both
  const categories = getExpenseCategories(sheet);
  const index = categories.findIndex(c => c.toString().toLowerCase() === category.toLowerCase());
  if (index !== -1) {
    return index + 2; // Categories start at column B
  }

  // Only add new categories to current year and future sheets
  const sheetYear = parseInt(sheet.getName());
  if (!isNaN(sheetYear) && sheetYear < new Date().getFullYear()) {
    throw new Error(`Category "${category}" does not exist in the ${sheetYear} sheet. Past year sheets cannot have new categories added.`);
  }

  // Insert the new column just before TOTAL
  const col = categories.length + 2;
  const usesFormulas = usesFormulaTotals(sheet);
  sheet.insertColumnBefore(col);
  sheet.getRange(2, col).setValue(category)
    .setFontWeight('bold')
    .setBackground('#34A853')
    .setFontColor('white');

  sheet.getRange(3, col, MONTHS.length, 1).setNumberFormat('$#,##0.00');
  if (usesFormulas) {
    writeTotalFormulas(sheet, col, 1);
  } else {
    sheet.getRange(3, col, MONTHS.length, 1).setValues(MONTHS.map(() => [0]));
  }

  // Annual total
  const colLetter = columnToLetter(col);
  sheet.getRange(15, col).setFormula(`=SUM(${colLetter}3:${colLetter}14)`)
    .setNumberFormat('$#,##0.00')
    .setFontWeight('bold')
    .setBackground('#FBBC04');

  updateTotalFormulas(sheet, col + 1);

  Logger.log(`Added new category "${category}" to sheet`);
  return col;
}

/**
 * Rewrites the TOTAL column (12 months and annual total) to include every
 * category column before it.
 */
function updateTotalFormulas(sheet, totalCol) {
  const lastCategory = columnToLetter(totalCol - 1);
  const formulas = [];
  for (let row = 3; row <= 15; row++) {
    formulas.push([`=SUM(B${row}:${lastCategory}${row})`]);
  }
  sheet.getRange(3, totalCol, formulas.length, 1).setFormulas(formulas);
}

/**
 * True if a summary cell adds up the logs itself.
 */
function isFormulaTotal(cell) {
  return cell.getFormula().includes('SUMIFS');
}

/**
 * True if the sheet's totals are formulas. Sheets made before formula totals
 * hold stored numbers until switchTotalsToFormulas is run on them.
 */
function usesFormulaTotals(sheet) {
  return sheet.getRange(3, 2, MONTHS.length, 1).getFormulas()
    .some(([formula]) => formula.includes('SUMIFS'));
}

/**
 * Returns the ranges the totals add up, as absolute references down to the last
 * row. They start at the log's header row so that a row inserted above the
 * first entry is still counted.
 */
function getLogReferences(sheet) {
  const headerRow = findTransactionLogStartRow(sheet) - 1;
  const manual = findManualLogColumns(sheet);
  const reference = col => `$${columnToLetter(col)}$${headerRow}:$${columnToLetter(col)}`;
  return {
    month: reference(2),
    category: reference(3),
    amount: reference(4),
    manualDate: reference(manual.date),
    manualCategory: reference(manual.category),
    manualAmount: reference(manual.amount)
  };
}

/**
 * Fills summary columns with formulas that add up the transaction log and the
 * manual entries log for each month and category.
 */
function writeTotalFormulas(sheet, firstCol, columnCount) {
  const log = getLogReferences(sheet);
  const year = sheet.getName();
  const formulas = MONTHS.map((month, i) => {
    const row = [];
    for (let col = firstCol; col < firstCol + columnCount; col++) {
      const category = `${columnToLetter(col)}$2`;
      row.push(
        `=SUMIFS(${log.amount},${log.month},$A${3 + i},${log.category},${category})` +
        `+SUMIFS(${log.manualAmount},${log.manualCategory},${category},` +
        `${log.manualDate},">="&DATE(${year},${i + 1},1),${log.manualDate},"<"&DATE(${year},${i + 2},1))`
      );
    }
    return row;
  });
  sheet.getRange(3, firstCol, MONTHS.length, columnCount).setFormulas(formulas);
}

/**
 * Adds a warning below the summary table that shows only when the logs hold
 * money the totals don't, such as an entry with a misspelled category.
 * It stays out of column A, which every receipt reads to find the next row.
 */
function writeTotalsCheck(sheet) {
  if (findTransactionLogStartRow(sheet) - 2 <= 16) return; // no free row 16 in this layout
  const log = getLogReferences(sheet);
  const total = `${columnToLetter(getExpenseTotalColumn(sheet))}15`;
  const difference = `SUM(${log.amount})+SUM(${log.manualAmount})-${total}`;
  sheet.getRange(16, 2)
    .setFormula(`=IF(ABS(${difference})<0.005,"","Logs and totals differ by "&TEXT(${difference},"$#,##0.00")&". Check categories, dates and typed-over totals.")`)
    .setFontWeight('bold')
    .setFontColor('#CC0000');
}

/**
 * Builds the manual entries log to the right of the transaction log (cols I-M).
 * Includes date picker validation and category dropdown.
 * Called once during sheet creation; also used to add the log to existing sheets.
 */
function createManualEntriesLog(sheet, year) {
  const titleRow = findTransactionLogStartRow(sheet) - 2; // same row as TX LOG title
  const headerRow = titleRow + 1;
  const firstDataRow = titleRow + 2;

  // Title - merged across 5 manual log columns
  sheet.getRange(titleRow, MANUAL_LOG_START_COL, 1, 5).merge()
    .setValue('MANUAL ENTRIES - ' + year)
    .setFontWeight('bold').setFontSize(14);

  // Headers
  sheet.getRange(headerRow, MANUAL_LOG_START_COL, 1, 5)
    .setValues([['Date', 'Category', 'Amount', 'Note', 'Added By']])
    .setFontWeight('bold')
    .setBackground('#34A853')
    .setFontColor('white');

  const bufferRows = 200;

  // Date validation — triggers calendar picker in Sheets
  const dateRange = sheet.getRange(firstDataRow, MANUAL_LOG_START_COL, bufferRows, 1);
  const dateRule = SpreadsheetApp.newDataValidation()
    .requireDate()
    .setAllowInvalid(false)
    .build();
  dateRange.setDataValidation(dateRule).setNumberFormat('MM/dd/yyyy');

  // Category dropdown from CATEGORIES array
  const catRange = sheet.getRange(firstDataRow, MANUAL_LOG_START_COL + 1, bufferRows, 1);
  const catRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CATEGORIES, true)
    .setAllowInvalid(true)
    .build();
  catRange.setDataValidation(catRule);

  // Amount column — currency format, supports negatives
  sheet.getRange(firstDataRow, MANUAL_LOG_START_COL + 2, bufferRows, 1)
    .setNumberFormat('$#,##0.00');

  // Column widths for the manual log
  sheet.setColumnWidth(MANUAL_LOG_START_COL, 110);     // Date
  sheet.setColumnWidth(MANUAL_LOG_START_COL + 1, 130); // Category
  sheet.setColumnWidth(MANUAL_LOG_START_COL + 2, 100); // Amount
  sheet.setColumnWidth(MANUAL_LOG_START_COL + 3, 180); // Note
  sheet.setColumnWidth(MANUAL_LOG_START_COL + 4, 100); // Added By
}

/**
 * Re-applies the category dropdown validation to the manual log after
 * the CATEGORIES array changes (called by regenerateSheetCategories).
 */
function refreshManualLogValidation(sheet) {
  const firstDataRow = findTransactionLogStartRow(sheet);
  const catRange = sheet.getRange(firstDataRow, findManualLogColumns(sheet).category, 200, 1);
  const catRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(CATEGORIES, true)
    .setAllowInvalid(true)
    .build();
  catRange.setDataValidation(catRule);
}

/**
 * Converts a 1-based column number to a letter (e.g. 1→A, 26→Z, 27→AA)
 */
function columnToLetter(col) {
  let letter = '';
  while (col > 0) {
    const remainder = (col - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    col = Math.floor((col - 1) / 26);
  }
  return letter;
}

/**
 * Creates a new sheet for the year with proper structure
 *
 * SHEET LAYOUT:
 * Rows 1-15:  Monthly Summary Table (title, headers, 12 months, annual total)
 * Row 16:     Blank, or a warning when the logs and totals differ
 * Row 17:     Transaction Log title (col A) | Manual Entries title (col I)
 * Row 18:     TX log headers (cols A-G)     | Manual log headers  (cols I-M)
 * Row 19+:    Transaction entries            | Manual entry rows
 */
function createYearSheet(spreadsheet, year) {
  const sheet = spreadsheet.insertSheet(year.toString());

  // Transaction Log header (cols A-G, rows 17-18)
  sheet.getRange(17, 1).setValue('TRANSACTION LOG - ' + year)
    .setFontWeight('bold').setFontSize(14);
  sheet.getRange(18, 1, 1, 7).setValues([[
    'Date', 'Month', 'Category', 'Amount', 'Receipt Link', 'Added By', 'Notes'
  ]]).setFontWeight('bold').setBackground('#4285F4').setFontColor('white');

  // Manual Entries Log (cols I-M, same rows 17-18+)
  createManualEntriesLog(sheet, year);

  // Monthly Summary Table (rows 1-15). Comes last because its formulas point at the logs
  createMonthlySummaryTable(sheet, year);
  writeTotalFormulas(sheet, 2, CATEGORIES.length);
  writeTotalsCheck(sheet);

  // Freeze rows through transaction log header
  sheet.setFrozenRows(18);
  
  // Set column widths
  sheet.setColumnWidth(1, 100); // Date/Month
  sheet.setColumnWidth(2, 120); // Month/Category in summary
  sheet.setColumnWidth(3, 120); // Category
  sheet.setColumnWidth(4, 100); // Amount
  sheet.setColumnWidth(5, 200); // Link
  sheet.setColumnWidth(6, 100); // Added By
  sheet.setColumnWidth(7, 150); // Notes/Additional categories
  sheet.setColumnWidth(8, 100); // Additional categories
  sheet.setColumnWidth(9, 100); // Additional categories
  
  return sheet;
}

/**
 * Draws the monthly summary table from the CATEGORIES array. The caller fills
 * in the category cells.
 */
function createMonthlySummaryTable(sheet, year) {
  // Title
  sheet.getRange(1, 1).setValue('MONTHLY SPENDING BY CATEGORY - ' + year)
    .setFontWeight('bold').setFontSize(14).setBackground('#E8F0FE');
  
  // Headers
  const headers = ['Month', ...CATEGORIES, 'TOTAL'];
  const totalCol = headers.length;
  sheet.getRange(2, 1, 1, headers.length)
    .setValues([headers])
    .setFontWeight('bold')
    .setBackground('#34A853')
    .setFontColor('white');
  
  // Month rows
  sheet.getRange(3, 1, MONTHS.length, 1).setValues(MONTHS.map(month => [month]));
  sheet.getRange(3, 2, MONTHS.length, headers.length - 1).setNumberFormat('$#,##0.00');
  sheet.getRange(3, totalCol, MONTHS.length, 1).setFontWeight('bold');
  
  // Annual totals row
  sheet.getRange(15, 1).setValue('ANNUAL TOTAL').setFontWeight('bold');
  const annualFormulas = CATEGORIES.map((category, j) => {
    const colLetter = columnToLetter(2 + j);
    return `=SUM(${colLetter}3:${colLetter}14)`;
  });
  sheet.getRange(15, 2, 1, CATEGORIES.length).setFormulas([annualFormulas]);
  sheet.getRange(15, 2, 1, headers.length - 1)
    .setNumberFormat('$#,##0.00')
    .setFontWeight('bold')
    .setBackground('#FBBC04');
  updateTotalFormulas(sheet, totalCol);
  
  // Format the table
  sheet.getRange(2, 1, MONTHS.length + 2, headers.length).setBorder(true, true, true, true, true, true);
}

/**
 * Adds a profit table 2 columns to the right of the expenses table
 * Works on all year-named sheets that don't already have the table
 */
function addProfitTable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  const yearSheets = [];
  for (const sheet of sheets) {
    const sheetName = sheet.getName();
    if (/^\d{4}$/.test(sheetName)) {
      yearSheets.push(sheet);
    }
  }
  
  if (yearSheets.length === 0) {
    SpreadsheetApp.getUi().alert('No year sheets found. Please initialize the spreadsheet first.');
    return;
  }
  
  let addedCount = 0;
  let skippedCount = 0;
  let skippedPastCount = 0;
  const currentYear = new Date().getFullYear();

  for (const sheet of yearSheets) {
    const sheetName = sheet.getName();

    if (parseInt(sheetName) < currentYear) {
      skippedPastCount++;
      continue;
    }

    if (sheetHasProfitTable(sheet)) {
      skippedCount++;
      continue;
    }

    addProfitTableToSheet(sheet, sheetName);
    addedCount++;
  }

  let message = '';
  if (addedCount > 0) {
    message += `Profit table added to ${addedCount} sheet(s).\n\n`;
  }
  if (skippedCount > 0) {
    message += `${skippedCount} sheet(s) already had the profit table.\n`;
  }
  if (skippedPastCount > 0) {
    message += `${skippedPastCount} past year sheet(s) skipped.`;
  }
  
  SpreadsheetApp.getUi().alert(
    'Profit Table Update Complete',
    message.trim(),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Checks if a sheet already has a profit table
 */
function sheetHasProfitTable(sheet) {
  const row1 = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return row1.some(v => v && v.toString().includes('PROFIT'));
}

/**
 * Adds the profit table to a specific sheet
 */
function addProfitTableToSheet(sheet, year) {
  const profitStartColumn = getExpenseTotalColumn(sheet) + 3;
  const profitStartColLetter = String.fromCharCode(65 + profitStartColumn - 1);
  
  const startRow = 1;
  
  sheet.getRange(startRow, profitStartColumn).setValue('MONTHLY PROFIT - ' + year)
    .setFontWeight('bold').setFontSize(14).setBackground('#E8F0FE');
  
  const profitHeaders = ['Month', 'Square', 'Other', 'TOTAL'];
  sheet.getRange(startRow + 1, profitStartColumn, 1, profitHeaders.length)
    .setValues([profitHeaders])
    .setFontWeight('bold')
    .setBackground('#9C27B0')
    .setFontColor('white');
  
  for (let i = 0; i < MONTHS.length; i++) {
    const row = startRow + 2 + i;
    sheet.getRange(row, profitStartColumn).setValue(MONTHS[i]);
    
    sheet.getRange(row, profitStartColumn + 1).setValue(0).setNumberFormat('$#,##0.00');
    sheet.getRange(row, profitStartColumn + 2).setValue(0).setNumberFormat('$#,##0.00');
    
    const totalFormula = `=SUM(${String.fromCharCode(65 + profitStartColumn)}${row}:${String.fromCharCode(65 + profitStartColumn + 1)}${row})`;
    sheet.getRange(row, profitStartColumn + 3).setFormula(totalFormula)
      .setNumberFormat('$#,##0.00').setFontWeight('bold');
  }
  
  const totalRow = startRow + 2 + MONTHS.length;
  sheet.getRange(totalRow, profitStartColumn).setValue('ANNUAL TOTAL').setFontWeight('bold');
  
  for (let j = 0; j < profitHeaders.length - 1; j++) {
    const col = profitStartColumn + j + 1;
    const colLetter = String.fromCharCode(65 + col - 1);
    const formula = `=SUM(${colLetter}${startRow + 2}:${colLetter}${totalRow - 1})`;
    sheet.getRange(totalRow, col).setFormula(formula)
      .setNumberFormat('$#,##0.00')
      .setFontWeight('bold')
      .setBackground('#FBBC04');
  }
  
  const profitTableRange = sheet.getRange(startRow + 1, profitStartColumn, MONTHS.length + 2, profitHeaders.length);
  profitTableRange.setBorder(true, true, true, true, true, true);
}

/**
 * Adds a net results table that shows monthly and yearly net (profit - expenses)
 * Works on all year-named sheets that have both expenses and profit tables
 */
function addNetResultsTable() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  const yearSheets = [];
  for (const sheet of sheets) {
    const sheetName = sheet.getName();
    if (/^\d{4}$/.test(sheetName)) {
      yearSheets.push(sheet);
    }
  }
  
  if (yearSheets.length === 0) {
    SpreadsheetApp.getUi().alert('No year sheets found. Please initialize the spreadsheet first.');
    return;
  }
  
  let addedCount = 0;
  let skippedExpenses = 0;
  let skippedProfit = 0;
  let skippedAlready = 0;
  let skippedPastCount = 0;
  const currentYear = new Date().getFullYear();

  for (const sheet of yearSheets) {
    const sheetName = sheet.getName();

    if (parseInt(sheetName) < currentYear) {
      skippedPastCount++;
      continue;
    }

    if (!sheetHasExpensesTable(sheet)) {
      skippedExpenses++;
      continue;
    }

    if (!sheetHasProfitTable(sheet)) {
      skippedProfit++;
      continue;
    }

    if (sheetHasNetResultsTable(sheet)) {
      skippedAlready++;
      continue;
    }

    addNetResultsTableToSheet(sheet, sheetName);
    addedCount++;
  }

  let message = '';
  if (addedCount > 0) {
    message += `Net results table added to ${addedCount} sheet(s).\n\n`;
  }
  if (skippedExpenses > 0) {
    message += `${skippedExpenses} sheet(s) missing expenses table.\n`;
  }
  if (skippedProfit > 0) {
    message += `${skippedProfit} sheet(s) missing profit table.\n`;
  }
  if (skippedAlready > 0) {
    message += `${skippedAlready} sheet(s) already had net results table.\n`;
  }
  if (skippedPastCount > 0) {
    message += `${skippedPastCount} past year sheet(s) skipped.`;
  }
  
  SpreadsheetApp.getUi().alert(
    'Net Results Table Update Complete',
    message.trim(),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Checks if a sheet has an expenses table
 */
function sheetHasExpensesTable(sheet) {
  const cellValue = sheet.getRange(1, 1).getValue();
  return cellValue && cellValue.toString().includes('SPENDING');
}

/**
 * Checks if a sheet already has a net results table
 */
function sheetHasNetResultsTable(sheet) {
  const row1 = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  return row1.some(v => v && v.toString().includes('NET'));
}

/**
 * Adds the net results table to a specific sheet
 */
function addNetResultsTableToSheet(sheet, year) {
  const profitColumns = 4;
  // Find profit table by scanning row 1 rather than relying on a fixed offset
  const row1 = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const profitStartColumn = row1.findIndex(v => v && v.toString().includes('PROFIT')) + 1;
  const netStartColumn = profitStartColumn + profitColumns + 1;
  
  const startRow = 1;
  
  const expensesTotalCol = getExpenseTotalColumn(sheet);
  const profitTotalCol = profitStartColumn + 3;
  const profitTotalColLetter = String.fromCharCode(64 + profitTotalCol);
  const expensesTotalColLetter = String.fromCharCode(64 + expensesTotalCol);
  
  sheet.getRange(startRow, netStartColumn).setValue('MONTHLY NET RESULTS - ' + year)
    .setFontWeight('bold').setFontSize(14).setBackground('#E8F0FE');
  
  const netHeaders = ['Month', 'Profit', 'Expenses', 'NET'];
  sheet.getRange(startRow + 1, netStartColumn, 1, netHeaders.length)
    .setValues([netHeaders])
    .setFontWeight('bold')
    .setBackground('#FF5722')
    .setFontColor('white');
  
  for (let i = 0; i < MONTHS.length; i++) {
    const row = startRow + 2 + i;
    sheet.getRange(row, netStartColumn).setValue(MONTHS[i]);
    
    sheet.getRange(row, netStartColumn + 1).setFormula(`=${profitTotalColLetter}${row}`)
      .setNumberFormat('$#,##0.00');
    
    sheet.getRange(row, netStartColumn + 2).setFormula(`=${expensesTotalColLetter}${row}`)
      .setNumberFormat('$#,##0.00');
    
    const netColLetter = String.fromCharCode(64 + netStartColumn + 3);
    const profitColLetter = String.fromCharCode(64 + netStartColumn + 1);
    const expenseColLetter = String.fromCharCode(64 + netStartColumn + 2);
    sheet.getRange(row, netStartColumn + 3).setFormula(`=${profitColLetter}${row}-${expenseColLetter}${row}`)
      .setNumberFormat('$#,##0.00').setFontWeight('bold');
  }
  
  const totalRow = startRow + 2 + MONTHS.length;
  sheet.getRange(totalRow, netStartColumn).setValue('YEARLY NET').setFontWeight('bold');
  
  sheet.getRange(totalRow, netStartColumn + 1).setFormula(`=${profitTotalColLetter}${totalRow}`)
    .setNumberFormat('$#,##0.00').setFontWeight('bold').setBackground('#FBBC04');
  
  sheet.getRange(totalRow, netStartColumn + 2).setFormula(`=${expensesTotalColLetter}${totalRow}`)
    .setNumberFormat('$#,##0.00').setFontWeight('bold').setBackground('#FBBC04');
  
  const netColLetter = String.fromCharCode(64 + netStartColumn + 3);
  const profitColLetter = String.fromCharCode(64 + netStartColumn + 1);
  const expenseColLetter = String.fromCharCode(64 + netStartColumn + 2);
  sheet.getRange(totalRow, netStartColumn + 3).setFormula(`=${profitColLetter}${totalRow}-${expenseColLetter}${totalRow}`)
    .setNumberFormat('$#,##0.00').setFontWeight('bold').setBackground('#34A853').setFontColor('white');
  
  const netTableRange = sheet.getRange(startRow + 1, netStartColumn, MONTHS.length + 2, netHeaders.length);
  netTableRange.setBorder(true, true, true, true, true, true);
}

/**
 * Shows a dialog to insert a new transaction manually
 */
function insertTransaction() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = new Date().getFullYear();
  
  let sheet = ss.getSheetByName(year.toString());
  if (!sheet) {
    SpreadsheetApp.getUi().alert('No sheet found for current year. Please initialize the spreadsheet first.');
    return;
  }
  
  const ui = SpreadsheetApp.getUi();
  
  const categoryList = CATEGORIES.join(', ');
  
  const response = ui.prompt(
    'Insert Transaction',
    'Enter transaction details (format: YYYY-MM-DD, Category, Amount, Your Name)\n\n' +
    'Example: 2026-01-15, Retail Shelf, 125.50, Levi\n\n' +
    `Valid categories: ${categoryList}`,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const input = response.getResponseText().trim();
  const parts = input.split(',').map(s => s.trim());
  
  if (parts.length < 4) {
    ui.alert('Error', 'Please enter all 4 fields: Date, Category, Amount, Your Name', ui.ButtonSet.OK);
    return;
  }
  
  const dateStr = parts[0];
  const category = parts[1];
  const amount = parseFloat(parts[2]);
  const userName = parts[3];
  
  if (isNaN(amount) || amount < 0) {
    ui.alert('Error', 'Amount must be a valid positive number', ui.ButtonSet.OK);
    return;
  }
  
  const date = parseReceiptDate(dateStr);
  if (isNaN(date.getTime())) {
    ui.alert('Error', 'Invalid date format. Use YYYY-MM-DD', ui.ButtonSet.OK);
    return;
  }
  
  const month = MONTHS[date.getMonth()];
  const transactionYear = date.getFullYear();
  
  if (transactionYear !== parseInt(year)) {
    const confirm = ui.alert(
      'Year Mismatch',
      `This date is for year ${transactionYear}, but current sheet is for ${year}. Add anyway?`,
      ui.ButtonSet.YES_NO
    );
    if (confirm !== ui.Button.YES) {
      return;
    }
  }
  
  try {
    addTransaction(sheet, date, month, category, amount, [], userName);
    updateMonthlySummary(sheet, month, category, amount);
    ui.alert('Success', `Transaction added:\n\nDate: ${dateStr}\nCategory: ${category}\nAmount: $${amount.toFixed(2)}\nBy: ${userName}`, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert('Error', 'Failed to add transaction: ' + error.message, ui.ButtonSet.OK);
  }
}

/**
 * Finds the first data row of the transaction log.
 * Handles both old layout (tx log at row 17, data at 19) and
 * new layout (tx log at row 32, data at 34) by scanning for the title.
 */
function findTransactionLogStartRow(sheet) {
  const index = sheet.getRange(15, 1, 35, 1).getValues()
    .findIndex(([value]) => value.toString().startsWith('TRANSACTION LOG'));
  return index === -1
    ? 19 // fallback: original layout (tx log title at row 17, data at row 19)
    : 15 + index + 2; // title row + header row + 1 = first data row
}

/**
 * Dynamically finds the starting column of the manual entries log by scanning
 * the title row for a cell containing "MANUAL ENTRIES". Falls back to
 * MANUAL_LOG_START_COL if not found (e.g. during initial creation).
 */
function findManualLogStartCol(sheet) {
  const titleRow = findTransactionLogStartRow(sheet) - 2;
  const index = sheet.getRange(titleRow, 1, 1, sheet.getLastColumn()).getValues()[0]
    .findIndex(value => value.toString().startsWith('MANUAL ENTRIES'));
  return index === -1 ? MANUAL_LOG_START_COL : index + 1;
}

/**
 * Returns the Date, Category and Amount columns of the manual entries log. They
 * aren't always side by side: when the summary table is wide enough to reach
 * over this log, adding a category inserts a column inside it.
 */
function findManualLogColumns(sheet) {
  const startCol = findManualLogStartCol(sheet);
  const headerRow = findTransactionLogStartRow(sheet) - 1;
  const width = Math.max(sheet.getLastColumn() - startCol + 1, 5);
  const headers = sheet.getRange(headerRow, startCol, 1, width).getValues()[0];
  const find = (name, usualOffset) => {
    const offset = headers.indexOf(name);
    return startCol + (offset === -1 ? usualOffset : offset);
  };
  return { date: startCol, category: find('Category', 1), amount: find('Amount', 2) };
}

/**
 * Adds a transaction to the log
 */
function addTransaction(sheet, date, month, category, amount, fileLinks, userName) {
  // Read column A once to find both the log and its next empty row. Reading row
  // by row gets slower with every receipt.
  const firstRow = 15;
  const maxRows = sheet.getMaxRows();
  const columnA = sheet.getRange(firstRow, 1, maxRows - firstRow + 1, 1).getValues();
  const titleIndex = columnA.findIndex(([value]) => value.toString().startsWith('TRANSACTION LOG'));
  let index = titleIndex === -1 ? 19 - firstRow : titleIndex + 2;
  while (index < columnA.length && columnA[index][0] !== '') {
    index++;
  }
  const row = firstRow + index;
  if (row > maxRows) {
    sheet.insertRowsAfter(maxRows, 500);
  }
  
  // Format date
  const dateFormatted = Utilities.formatDate(date, Session.getScriptTimeZone(), 'MM/dd/yyyy');
  
  // Add the transaction
  const links = fileLinks || [];
  sheet.getRange(row, 1, 1, 6).setValues([[
    dateFormatted,
    month,
    category,
    amount,
    links.length === 1 ? `=HYPERLINK("${links[0]}", "View Receipt")` : '',
    userName
  ]]);
  
  // Format amount as currency
  sheet.getRange(row, 4).setNumberFormat('$#,##0.00');
  
  if (links.length > 1) {
    // Multiple photos - a cell can't hold several HYPERLINK formulas, so link
    // each "Photo N" label with rich text instead
    const labels = links.map((link, index) => `Photo ${index + 1}`);
    const richText = SpreadsheetApp.newRichTextValue().setText(labels.join(', '));
    let start = 0;
    links.forEach((link, index) => {
      const end = start + labels[index].length;
      richText.setLinkUrl(start, end, link);
      start = end + 2; // skip the ', ' separator
    });
    sheet.getRange(row, 5).setRichTextValue(richText.build());
  }
}

/**
 * Adds an amount to a stored total in the monthly summary table. Does nothing
 * if the total is a formula, which already counts the logs.
 */
function updateMonthlySummary(sheet, month, category, amount) {
  // Summary table starts at row 1, header at row 2, first month at row 3
  const firstMonthRow = 3;
  const monthIndex = MONTHS.indexOf(month);
  
  if (monthIndex === -1) {
    throw new Error('Invalid month: ' + month);
  }
  
  // Find category column dynamically
  const categoryIndex = getExpenseCategories(sheet).indexOf(category);
  
  if (categoryIndex === -1) {
    throw new Error('Category not found in sheet: ' + category);
  }
  
  const row = firstMonthRow + monthIndex;
  const col = categoryIndex + 2; // Categories start at column B
  
  const cell = sheet.getRange(row, col);
  if (isFormulaTotal(cell)) return;
  
  // Get current value and add new amount
  const currentValue = cell.getValue() || 0;
  cell.setValue(currentValue + parseFloat(amount));
}

/**
 * Reads unapplied rows from the manual entries log (cols I-M), confirms with
 * the user, applies each to the monthly summary, and marks the rows green.
 * Only for sheets with stored totals: formula totals count manual entries as
 * soon as they are typed.
 */
function applyManualEntries() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (!/^\d{4}$/.test(sheet.getName())) {
    ui.alert('Wrong Sheet', 'Navigate to a year sheet (e.g. "2026") first.', ui.ButtonSet.OK);
    return;
  }

  if (usesFormulaTotals(sheet)) {
    ui.alert('Already Counted', 'This sheet adds manual entries to the totals automatically.', ui.ButtonSet.OK);
    return;
  }

  const firstDataRow = findTransactionLogStartRow(sheet);
  const manualStartCol = findManualLogStartCol(sheet);
  const sheetYear = sheet.getName();

  // Scan all manual log columns to find the last row with any data,
  // since the date column might be empty while other columns have values.
  const scanRows = Math.min(2000, sheet.getMaxRows() - firstDataRow + 1);
  const manualColData = sheet.getRange(firstDataRow, manualStartCol, scanRows, 5).getValues();
  let lastManualRow = firstDataRow - 1;
  for (let i = manualColData.length - 1; i >= 0; i--) {
    if (manualColData[i].some(cell => cell !== '')) {
      lastManualRow = firstDataRow + i;
      break;
    }
  }

  const pending = [];

  for (let row = firstDataRow; row <= lastManualRow; row++) {
    const dateVal = sheet.getRange(row, manualStartCol).getValue();
    const category = sheet.getRange(row, manualStartCol + 1).getValue();
    const amount = sheet.getRange(row, manualStartCol + 2).getValue();
    const note = sheet.getRange(row, manualStartCol + 3).getValue();

    if (!dateVal || !category || amount === '' || amount === null) continue;

    // Skip already-applied rows (marked green)
    const bg = sheet.getRange(row, manualStartCol).getBackground();
    if (bg === APPLIED_COLOR) continue;

    const date = new Date(dateVal);
    if (isNaN(date.getTime())) continue;

    const entryYear = date.getFullYear().toString();
    if (entryYear !== sheetYear) {
      Logger.log(`Manual entry row ${row} has date from ${entryYear}, skipped on ${sheetYear} sheet`);
      continue;
    }

    const numericAmount = parseFloat(amount);
    if (isNaN(numericAmount)) continue;

    const month = MONTHS[date.getMonth()];
    pending.push({ row, date, month, category, amount: numericAmount, note });
  }

  if (pending.length === 0) {
    ui.alert('No Entries', 'No unapplied manual entries found in the log.', ui.ButtonSet.OK);
    return;
  }

  const lines = pending.map(p => {
    const dateStr = Utilities.formatDate(p.date, Session.getScriptTimeZone(), 'MM/dd');
    const sign = p.amount >= 0 ? '+' : '';
    const noteStr = p.note ? `  (${p.note})` : '';
    return `${dateStr} / ${p.category}: ${sign}${p.amount.toFixed(2)}${noteStr}`;
  });

  const confirm = ui.alert(
    'Apply Manual Entries',
    `Apply ${pending.length} entr(ies) to the monthly summary?\n\n${lines.join('\n')}`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  let appliedCount = 0;
  const skipped = [];

  const completed = runWithLock(ui, () => {
    const categories = getExpenseCategories(sheet);
    // Look this up again: a receipt with a new category may have shifted the log
    const currentStartCol = findManualLogStartCol(sheet);

    for (const p of pending) {
      if (!categories.includes(p.category)) {
        skipped.push(`row ${p.row} (${p.category})`);
        continue;
      }
      updateMonthlySummary(sheet, p.month, p.category, p.amount);
      // Mark row as applied with light green background
      sheet.getRange(p.row, currentStartCol, 1, 5).setBackground(APPLIED_COLOR);
      appliedCount++;
    }
  });
  if (!completed) return;

  let doneMsg = `${appliedCount} new item(s) applied to the monthly summary.`;
  if (skipped.length) {
    doneMsg += `\n\nSkipped, category not in the summary table: ${skipped.join(', ')}`;
  }
  ui.alert('Done', doneMsg, ui.ButtonSet.OK);
}

/**
 * Replaces the stored totals on the active year sheet with formulas that add up
 * the logs. Shows any totals that don't match the logs first, and can keep them
 * by adding adjustment rows to the manual entries log.
 */
function switchTotalsToFormulas() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  const title = 'Switch Totals to Formulas';

  if (!/^\d{4}$/.test(sheet.getName())) {
    ui.alert('Wrong Sheet', 'Navigate to a year sheet (e.g. "2026") first.', ui.ButtonSet.OK);
    return;
  }
  if (usesFormulaTotals(sheet)) {
    ui.alert(title, 'This sheet already uses formulas.', ui.ButtonSet.OK);
    return;
  }
  const titleRow = findTransactionLogStartRow(sheet) - 2;
  const manualTitle = sheet.getRange(titleRow, findManualLogStartCol(sheet)).getValue();
  if (!manualTitle.toString().startsWith('MANUAL ENTRIES')) {
    ui.alert(title, 'Run Receipt Tracking → Add Manual Entries Log (Migration) first.', ui.ButtonSet.OK);
    return;
  }
  const categories = getExpenseCategories(sheet);
  const names = categories.map(c => c.toString().toLowerCase());
  const duplicates = categories.filter((c, j) => names.indexOf(names[j]) !== j);
  if (duplicates.length) {
    ui.alert(title, `Two columns have the same category name, so receipts would be counted twice: ${duplicates.join(', ')}. Merge them first.`, ui.ButtonSet.OK);
    return;
  }

  const stored = sheet.getRange(3, 2, MONTHS.length, categories.length).getValues();
  const logs = sumLogs(sheet, categories);
  const lines = [];
  stored.forEach((row, i) => row.forEach((value, j) => {
    if (centsBetween(value, logs.applied[i][j]) !== 0) {
      lines.push(`${MONTHS[i]} / ${categories[j]}: table ${(Number(value) || 0).toFixed(2)}, logs ${logs.applied[i][j].toFixed(2)}`);
    }
  }));

  const pendingNote = logs.pendingCount
    ? `\n\n${logs.pendingCount} manual entr(ies) not yet added to the table will now be counted.`
    : '';
  let keepTotals = false;
  if (lines.length) {
    const shown = lines.slice(0, 15).join('\n') + (lines.length > 15 ? `\n...and ${lines.length - 15} more` : '');
    const answer = ui.alert(
      title,
      `${lines.length} total(s) don't match the logs:\n\n${shown}${pendingNote}\n\n` +
      'Yes: keep the table totals, by adding adjustment rows to the manual entries log.\n' +
      'No: use the log amounts.\n' +
      'Cancel: change nothing.',
      ui.ButtonSet.YES_NO_CANCEL
    );
    if (answer !== ui.Button.YES && answer !== ui.Button.NO) return;
    keepTotals = answer === ui.Button.YES;
  } else {
    const answer = ui.alert(title, `All totals match the logs.${pendingNote}\n\nSwitch to formulas?`, ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;
  }

  let switched = false;
  if (!runWithLock(ui, () => { switched = replaceTotalsWithFormulas(sheet, keepTotals); })) return;
  ui.alert(title, switched
    ? 'Done. Totals now update when you add, edit or delete a row in either log.'
    : 'The formulas gave unexpected totals, so the old totals were put back. Nothing changed.', ui.ButtonSet.OK);
}

/**
 * Whole cents between two amounts. Blank or text cells count as 0.
 */
function centsBetween(a, b) {
  return Math.round(((Number(a) || 0) - (Number(b) || 0)) * 100);
}

/**
 * Adds up both logs by [month][category], matching rows the way the SUMIFS
 * totals do. Entries already added to the stored totals and manual entries
 * still waiting to be added are kept apart.
 */
function sumLogs(sheet, categories) {
  const names = categories.map(c => c.toString().toLowerCase());
  const emptyGrid = () => MONTHS.map(() => categories.map(() => 0));
  const applied = emptyGrid();
  const pending = emptyGrid();
  let pendingCount = 0;

  const add = (grid, monthIndex, category, amount) => {
    const j = names.indexOf(category.toString().toLowerCase());
    if (monthIndex === -1 || j === -1 || typeof amount !== 'number') return false;
    grid[monthIndex][j] += amount;
    return true;
  };

  const firstRow = findTransactionLogStartRow(sheet);
  const rowCount = sheet.getMaxRows() - firstRow + 1;
  sheet.getRange(firstRow, 2, rowCount, 3).getValues().forEach(([month, category, amount]) => {
    add(applied, MONTHS.indexOf(month), category, amount);
  });

  const manual = findManualLogColumns(sheet);
  const manualRange = sheet.getRange(firstRow, manual.date, rowCount, manual.amount - manual.date + 1);
  const colors = manualRange.getBackgrounds();
  manualRange.getValues().forEach((row, i) => {
    const dateValue = row[0];
    const category = row[manual.category - manual.date];
    const amount = row[manual.amount - manual.date];
    const date = new Date(dateValue);
    if (dateValue === '' || date.getFullYear().toString() !== sheet.getName()) return;
    const isApplied = colors[i][0] === APPLIED_COLOR;
    const counted = add(isApplied ? applied : pending, date.getMonth(), category, amount);
    if (counted && !isApplied) pendingCount++;
  });

  return { applied, pending, pendingCount };
}

/**
 * Writes the formulas, then checks what they add up to. Puts the old totals back
 * and returns false if any result isn't what the logs say it should be.
 */
function replaceTotalsWithFormulas(sheet, keepTotals) {
  const categories = getExpenseCategories(sheet);
  const totals = sheet.getRange(3, 2, MONTHS.length, categories.length);
  const oldValues = totals.getValues();
  const oldFormulas = totals.getFormulas();
  const logs = sumLogs(sheet, categories);

  const adjustments = [];
  const expected = oldValues.map((row, i) => row.map((value, j) => {
    const difference = keepTotals ? centsBetween(value, logs.applied[i][j]) / 100 : 0;
    if (difference !== 0) {
      // Noon, so a time zone difference can't move it into the previous month
      const date = new Date(Number(sheet.getName()), i, 1, 12);
      adjustments.push({ date, category: categories[j], amount: difference, note: 'Adjustment: total before formulas' });
    }
    return logs.applied[i][j] + logs.pending[i][j] + difference;
  }));

  const adjustmentRange = adjustments.length ? appendManualEntries(sheet, adjustments) : null;
  writeTotalFormulas(sheet, 2, categories.length);
  SpreadsheetApp.flush();

  const isCorrect = totals.getValues().every((row, i) => row.every((value, j) =>
    typeof value === 'number' && centsBetween(value, expected[i][j]) === 0
  ));
  if (!isCorrect) {
    totals.setValues(oldValues.map((row, i) => row.map((value, j) => oldFormulas[i][j] || value)));
    if (adjustmentRange) adjustmentRange.clearContent();
    return false;
  }
  writeTotalsCheck(sheet);
  return true;
}

/**
 * Adds { date, category, amount, note } rows below the last manual entry and
 * returns their range.
 */
function appendManualEntries(sheet, entries) {
  const firstRow = findTransactionLogStartRow(sheet);
  const manual = findManualLogColumns(sheet);
  const width = manual.amount - manual.date + 2; // through the Note column
  const maxRows = sheet.getMaxRows();
  const rows = sheet.getRange(firstRow, manual.date, maxRows - firstRow + 1, width).getValues();
  let used = rows.length;
  while (used > 0 && rows[used - 1].every(cell => cell === '')) {
    used--;
  }
  const missingRows = firstRow + used + entries.length - 1 - maxRows;
  if (missingRows > 0) {
    sheet.insertRowsAfter(maxRows, missingRows);
  }
  const values = entries.map(entry => {
    const row = new Array(width).fill('');
    row[0] = entry.date;
    row[manual.category - manual.date] = entry.category;
    row[manual.amount - manual.date] = entry.amount;
    row[width - 1] = entry.note;
    return row;
  });
  return sheet.getRange(firstRow + used, manual.date, entries.length, width).setValues(values);
}

/**
 * Rebuilds the monthly summary table headers and adjustments table headers
 * from the current CATEGORIES array, preserving existing cell values for
 * categories that are still present.
 */
function regenerateSheetCategories() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (!/^\d{4}$/.test(sheet.getName())) {
    ui.alert('Wrong Sheet', 'Navigate to a year sheet (e.g. "2026") first.', ui.ButtonSet.OK);
    return;
  }

  const sheetCategories = getExpenseCategories(sheet).filter(h => h);

  // Compute diff
  const surviving = CATEGORIES.filter(c => sheetCategories.includes(c));
  const dropped = sheetCategories.filter(c => !CATEGORIES.includes(c));
  const added = CATEGORIES.filter(c => !sheetCategories.includes(c));

  let confirmMsg = 'Reorganize the summary table to match the CATEGORIES array.\n\n';
  if (surviving.length) confirmMsg += `Keeping (data preserved): ${surviving.join(', ')}\n`;
  if (usesFormulaTotals(sheet)) {
    if (added.length) confirmMsg += `Adding: ${added.join(', ')}\n`;
    if (dropped.length) confirmMsg += `Removing (entries stay in the logs but won't be counted): ${dropped.join(', ')}\n`;
  } else {
    if (added.length) confirmMsg += `Adding (fresh $0.00): ${added.join(', ')}\n`;
    if (dropped.length) confirmMsg += `Removing (data will be lost): ${dropped.join(', ')}\n`;
  }
  confirmMsg += '\nContinue?';

  const confirm = ui.alert('Regenerate Categories', confirmMsg, ui.ButtonSet.YES_NO);
  if (confirm !== ui.Button.YES) return;

  if (!runWithLock(ui, () => rebuildSummaryTables(sheet))) return;

  // Refresh the category dropdown in the manual entries log
  refreshManualLogValidation(sheet);

  ui.alert('Done', `Categories regenerated.\n\nKept: ${surviving.join(', ') || 'none'}\nAdded: ${added.join(', ') || 'none'}\nRemoved: ${dropped.join(', ') || 'none'}`, ui.ButtonSet.OK);
}

/**
 * Rewrites the summary, profit and net tables from the CATEGORIES array.
 * Reads every value it needs before clearing anything.
 */
function rebuildSummaryTables(sheet) {
  const totalCols = sheet.getLastColumn();

  // Capture the category totals
  const usesFormulas = usesFormulaTotals(sheet);
  const sheetCategories = getExpenseCategories(sheet);
  const oldTotals = sheet.getRange(3, 2, MONTHS.length, sheetCategories.length);
  const oldValues = oldTotals.getValues();
  const oldFormulas = oldTotals.getFormulas();

  // Find profit table's current column by scanning row 1 for "PROFIT"
  let oldProfitStartCol = -1;
  const row1Values = sheet.getRange(1, 1, 1, totalCols).getValues()[0];
  for (let c = 0; c < row1Values.length; c++) {
    if (row1Values[c] && row1Values[c].toString().includes('PROFIT')) {
      oldProfitStartCol = c + 1; // 1-based
      break;
    }
  }

  // Save profit table data (Square + Other, rows 3-14)
  const savedProfitData = []; // array of [square, other] per month
  let hasProfitTable = oldProfitStartCol !== -1;
  if (hasProfitTable) {
    for (let i = 0; i < MONTHS.length; i++) {
      const row = 3 + i;
      const square = sheet.getRange(row, oldProfitStartCol + 1).getValue();
      const other = sheet.getRange(row, oldProfitStartCol + 2).getValue();
      savedProfitData.push([square, other]);
    }
  }

  // Clear all three old tables, including the profit and net titles in row 1. A
  // leftover title would be mistaken for the real table's position.
  sheet.getRange(2, 1, 14, totalCols).clear();
  sheet.getRange(1, 2, 1, totalCols - 1).clear();

  createMonthlySummaryTable(sheet, sheet.getName());

  // Returns the number a category had, or '' if it is new or its total was a formula
  const getOldNumber = (monthIndex, category) => {
    const j = sheetCategories.indexOf(category);
    return j === -1 || oldFormulas[monthIndex][j].includes('SUMIFS') ? '' : oldValues[monthIndex][j];
  };
  if (usesFormulas) {
    writeTotalFormulas(sheet, 2, CATEGORIES.length);
    writeTotalsCheck(sheet);
    // A number typed over a formula stays as typed
    MONTHS.forEach((month, i) => CATEGORIES.forEach((category, j) => {
      const typed = getOldNumber(i, category);
      if (typed !== '') sheet.getRange(3 + i, 2 + j).setValue(typed);
    }));
  } else {
    sheet.getRange(3, 2, MONTHS.length, CATEGORIES.length)
      .setValues(MONTHS.map((month, i) => CATEGORIES.map(category => getOldNumber(i, category) || 0)));
  }

  // Re-place profit table at its new correct column
  if (hasProfitTable) {
    const year = sheet.getName();
    addProfitTableToSheet(sheet, year);

    // Restore the saved Square + Other values (addProfitTableToSheet writes 0s)
    const newProfitStartCol = getExpenseTotalColumn(sheet) + 3; // same formula as addProfitTableToSheet
    for (let i = 0; i < MONTHS.length; i++) {
      const row = 3 + i;
      sheet.getRange(row, newProfitStartCol + 1).setValue(savedProfitData[i][0]).setNumberFormat('$#,##0.00');
      sheet.getRange(row, newProfitStartCol + 2).setValue(savedProfitData[i][1]).setNumberFormat('$#,##0.00');
    }

    // Re-place net results table if it existed
    if (row1Values.some(v => v && v.toString().includes('NET'))) {
      addNetResultsTableToSheet(sheet, year);
    }
  }
}

/**
 * Migration: adds the manual entries log to an existing year sheet that was
 * created before this feature was added. Safe to run on any year sheet.
 */
function addManualEntriesLogToSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();

  if (!/^\d{4}$/.test(sheet.getName())) {
    ui.alert('Wrong Sheet', 'Navigate to a year sheet (e.g. "2026") first.', ui.ButtonSet.OK);
    return;
  }

  // Check if manual log already exists by scanning the title row
  const titleRow = findTransactionLogStartRow(sheet) - 2;
  const lastCol = Math.max(sheet.getLastColumn(), MANUAL_LOG_START_COL);
  const titleRowValues = sheet.getRange(titleRow, 1, 1, lastCol).getValues()[0];
  const alreadyExists = titleRowValues.some(v => v && v.toString().startsWith('MANUAL ENTRIES'));
  if (alreadyExists) {
    ui.alert('Already Exists', 'This sheet already has a manual entries log.', ui.ButtonSet.OK);
    return;
  }

  createManualEntriesLog(sheet, sheet.getName());
  ui.alert('Done', 'Manual entries log added to the right of the transaction log.', ui.ButtonSet.OK);
}

/**
 * INITIALIZATION - Run this once to set up the spreadsheet
 * This creates the current year sheet with proper structure
 */
function initializeSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = new Date().getFullYear();
  
  // Check if sheet already exists
  let sheet = ss.getSheetByName(year.toString());
  if (sheet) {
    const ui = SpreadsheetApp.getUi();
    const response = ui.alert(
      'Sheet Already Exists',
      `A sheet for ${year} already exists. Do you want to recreate it? (This will delete existing data)`,
      ui.ButtonSet.YES_NO
    );
    
    if (response === ui.Button.YES) {
      ss.deleteSheet(sheet);
      sheet = createYearSheet(ss, year);
      Logger.log(`Sheet for ${year} recreated successfully`);
    } else {
      Logger.log('Initialization cancelled');
      return;
    }
  } else {
    sheet = createYearSheet(ss, year);
    Logger.log(`Sheet for ${year} created successfully`);
  }
  
  SpreadsheetApp.getUi().alert(
    'Initialization Complete!',
    `The ${year} sheet has been created with:\n\n` +
    '✓ Transaction log header\n' +
    '✓ Monthly summary table\n' +
    '✓ All categories configured\n\n' +
    'You can now start adding receipts or run populateTestData() to add sample data.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * Helper function to manually create current year sheet (legacy support)
 */
function initializeCurrentYear() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = new Date().getFullYear();
  createYearSheet(ss, year);
}

/**
 * Asks before a test tool writes to the real year sheet.
 */
function confirmTestData() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert(
    'Write test data?',
    `This adds fake receipts to the real ${new Date().getFullYear()} sheet and its totals. There is no menu option to remove them.`,
    ui.ButtonSet.YES_NO
  );
  return response === ui.Button.YES;
}

/**
 * POPULATE TEST DATA - Adds realistic fake data to see how the sheet looks
 * Run this after initializing the spreadsheet to see it in action
 */
function populateTestData() {
  if (!confirmTestData()) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = new Date().getFullYear();

  // Make sure the sheet exists
  let sheet = ss.getSheetByName(year.toString());
  if (!sheet) {
    sheet = createYearSheet(ss, year);
    Logger.log('Created sheet for ' + year);
  }

  const users = Object.values(getApiKeyUsers());

  // Build test entries dynamically from the current CATEGORIES array.
  // Spreads entries across all 12 months: every category gets at least one
  // entry per month, cycling through users.
  const testData = [];
  const months = [
    { num: '01', days: [3, 8, 15, 22, 28] },
    { num: '02', days: [3, 8, 14, 20, 27] },
    { num: '03', days: [2, 7, 12, 18, 25] },
    { num: '04', days: [1, 6, 11, 17, 24] },
    { num: '05', days: [2, 7, 13, 19, 27] },
    { num: '06', days: [3, 8, 14, 20, 27] },
    { num: '07', days: [1, 7, 12, 18, 25] },
    { num: '08', days: [2, 8, 14, 20, 28] },
    { num: '09', days: [3, 9, 15, 21, 28] },
    { num: '10', days: [1, 6, 12, 18, 25] },
    { num: '11', days: [2, 7, 13, 19, 26] },
    { num: '12', days: [1, 6, 12, 18, 24] },
  ];

  // Simple deterministic amount generator — varies by category index and month
  // so the summary table has visually distinct, non-uniform values.
  function testAmount(catIndex, monthIndex, dayIndex) {
    const base = 50 + (catIndex * 73 + monthIndex * 37 + dayIndex * 19) % 450;
    return Math.round(base * 100) / 100;
  }

  let entryIndex = 0;
  months.forEach((month, monthIndex) => {
    CATEGORIES.forEach((category, catIndex) => {
      // Use a subset of days so we don't flood the log — one entry per category per month
      const day = month.days[catIndex % month.days.length];
      const date = `${year}-${month.num}-${String(day).padStart(2, '0')}`;
      const user = users[entryIndex % users.length];
      const amount = testAmount(catIndex, monthIndex, catIndex);
      testData.push({ date, category, amount, user });
      entryIndex++;
    });
  });

  // Add all test receipts
  Logger.log('Adding test data...');
  let count = 0;

  testData.forEach(receipt => {
    try {
      const fakeLink = `https://drive.google.com/file/d/TEST_${receipt.date}_${receipt.category.replace(/\W+/g, '_')}`;
      addReceipt(receipt.date, receipt.category, receipt.amount, [fakeLink], receipt.user);
      count++;
    } catch (error) {
      Logger.log(`Error adding receipt for ${receipt.date} / ${receipt.category}: ${error.toString()}`);
    }
  });

  Logger.log(`Successfully added ${count} test receipts`);

  SpreadsheetApp.getUi().alert(
    'Test Data Added!',
    `Added ${count} test receipts across 12 months.\n\n` +
    `Categories used: ${CATEGORIES.join(', ')}\n` +
    `Users: ${users.join(', ')}\n\n` +
    'Check the transaction log and monthly summary table!',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}


/**
 * Test function - simulates a complete API call with multiple photo upload
 * Demonstrates uploading multiple photos for a single transaction
 */
function testAddReceiptWithMultiplePhotos() {
  // Create simple test images (1x1 red pixel JPEG)
  const testImageBase64 = '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQH/2wBDAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQH/wAARCAABAAEDASIAAhEBAxEB/8QAFQABAQAAAAAAAAAAAAAAAAAAAAv/xAAUEAEAAAAAAAAAAAAAAAAAAAAA/8QAFQEBAQAAAAAAAAAAAAAAAAAAAAX/xAAUEQEAAAAAAAAAAAAAAAAAAAAA/9oADAMBAAIRAxEAPwA2Af/Z';
  
  try {
    const testCategory = CATEGORIES[0];
    const fileLinks = uploadPhotosToDrive(
      [testImageBase64, testImageBase64, testImageBase64], // 3 photos
      parseReceiptDate('2025-10-08'),
      testCategory
    );
    Logger.log('Photos uploaded successfully: ' + fileLinks.length + ' files');

    const result = addReceipt(
      '2025-10-08',
      testCategory,
      125.75,
      fileLinks,
      'Test User'
    );
    Logger.log(result);
  } catch (error) {
    Logger.log('Test failed: ' + error.toString());
  }
}

/**
 * Test function - demonstrates category alias usage
 * Shows that simplified inputs like "products", "repair", "fuel" work
 */
function testCategoryAliases() {
  Logger.log('Testing category aliases...\n');

  // Derive test cases directly from CATEGORY_ALIASES so this stays in sync with Config.js
  Object.entries(CATEGORY_ALIASES).forEach(([input, expected]) => {
    const resolved = CATEGORY_ALIASES[input.toLowerCase()];
    const status = resolved === expected ? '✓' : '✗';
    Logger.log(`${status} "${input}" → "${resolved}" (expected: "${expected}")`);
  });

  Logger.log('\nRun showValidCategories() to see all valid inputs.');
}

/**
 * Test function - demonstrates dynamic category creation
 * Shows that new categories are automatically added to the sheet
 */
function testDynamicCategories() {
  if (!confirmTestData()) return;

  Logger.log('Testing dynamic category creation...\n');
  
  const year = new Date().getFullYear();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(year.toString());
  
  if (!sheet) {
    sheet = createYearSheet(ss, year);
    Logger.log(`Created sheet for ${year}`);
  }
  
  const testCategories = [
    'Marketing',
    'Software Licenses', 
    'Travel Expenses',
    'Equipment Purchase',
    'Professional Services'
  ];
  
  Logger.log('Adding receipts with new categories...');
  
  testCategories.forEach((category, index) => {
    try {
      const result = addReceipt(
        `${year}-10-${String(index + 1).padStart(2, '0')}`,
        category,
        100 + (index * 25),
        [`https://drive.google.com/file/d/test_${category.replace(/\s+/g, '_')}`],
        'Test User'
      );
      Logger.log(`✓ Added "${category}": ${result}`);
    } catch (error) {
      Logger.log(`✗ Failed to add "${category}": ${error.toString()}`);
    }
  });
  
  Logger.log('\n======================');
  Logger.log('✓ DYNAMIC CATEGORY TEST COMPLETE');
  Logger.log('======================');
  Logger.log('Check the spreadsheet to see the new categories added to the monthly summary table.');
}

/**
 * Get Receipts folder ID helper
 */
function createReceiptsFolderAndGetId() {
  const folder = DriveApp.createFolder('Receipts');
  Logger.log('Receipts folder created!');
  Logger.log('Folder ID: ' + folder.getId());
  Logger.log('Set RECEIPTS_FOLDER_ID in Script Properties to this ID');
  return folder.getId();
}