const CONFIG = {
  INFO_SHEET_NAME: 'Info (PLEASE READ)',
  TREAT_UNCHECKED_AS_EMPTY: true, // Treats unchecked checkboxes (false) as empty

  // Shared colors (adjust hex codes if you prefer lighter/darker shades)
  COLORS: {
    RED: '#EA4335',               // Important missing OR experimental full-row alert OR TL outline
    ORANGE: '#FFA500',            // Semi-important missing OR conditional secondary missing
    GREEN: '#34A853',             // Flag column complete OR full-row override when Col E is TRUE
    DEFAULT: null                 // Clears override so alternating row colors show through
  },

  // Per-sheet configurations
  SHEETS: [
    // =========================================================================
    // 1. FZCO CLIENT DATA
    // =========================================================================
    {
      sheetName: 'FZCO Client Data',
      counterCell: 'E1',                 // FZCO assignment counter on "Info" (Col D filled & Col E unticked)
      headerRows: 5,                     // Rows 1 to 5 are frozen; checks start at Row 6
      triggerCol: 'D',                   // Only run flag checks if Column D is populated
      overrideGreenCol: 'E',             // Checkbox column: if TRUE, colors row GREEN & excludes from counter
      overrideGreenExcludeCols: ['F:P'], // Columns excluded from full-row green override (keeps Red/Orange/Green signals)

      flagGroups: [
        {
          name: 'Personal Details',
          flagCol: 'G',
          important: ['W', 'Z', 'AA', 'AB', 'AG'],
          semiImportant: ['V', 'X', 'Y', 'CQ', 'CR', 'CS', 'AZ', 'CZ']
        },
        {
          name: 'Contact Information',
          flagCol: 'I',
          important: ['BT', 'BU', 'BX', 'CE'],
          semiImportant: ['BY']
        },
        {
          name: 'Identification Details',
          flagCol: 'K',
          important: ['CN', 'CP', 'CW', 'CX', 'CY'],
          semiImportant: ['CO']
        },
        {
          name: 'Source of Funds',
          flagCol: 'M',
          important: ['AV', 'AW'],
          semiImportant: ['CK', 'CL', 'CM']
        },
        {
          name: 'Declaration',
          flagCol: 'O',
          important: ['Q', 'R', 'S'],
          semiImportant: []
        }
      ],

      pairedFlagGroups: [],
      externalCheckboxChecks: [],

      // EXPERIMENTAL: Toggle to false to disable the BD / BE / BF full-row red alert
      enableExperimentalDeclarationCheck: true,
      experimentalDeclarationRules: [
        { col: 'BD', expected: 'YES' },
        { col: 'BE', expected: 'YES' },
        { col: 'BF', expected: 'NO' }
      ]
    },

    // =========================================================================
    // 2. LLC CLIENT DATA
    // =========================================================================
    {
      sheetName: 'LLC Client Data',
      counterCell: 'I1',                 // LLC assignment counter on "Info" (Col D filled & Col E unticked)
      headerRows: 5,                     // Rows 1 to 5 are frozen (Cols A:R frozen); checks start at Row 6
      triggerCol: 'D',                   // Only run flag checks if Column D is populated
      overrideGreenCol: 'E',             // Checkbox column: if TRUE, colors row GREEN & excludes from counter
      overrideGreenExcludeCols: ['F:P'], // Columns excluded from full-row green override (keeps Red/Orange/Green signals)

      flagGroups: [
        {
          name: 'Company',
          flagCol: 'G',
          important: ['V', 'W'],
          semiImportant: []
        },
        {
          name: 'UBO Info',
          flagCol: 'I',
          important: ['Y'],
          semiImportant: ['X', 'AA']
        },
        {
          name: 'Date',
          flagCol: 'K',
          important: ['S', 'T', 'U'],
          semiImportant: []
        }
      ],

      // Conditional paired flags on LLC Client Data:
      // - Passport primary important cols: CW:CY and DA:DF; semi-important: CZ (does not block Green)
      // - Emirates ID secondary important cols: DG:DP
      // - If one is complete (Green) and the other is missing, the missing one is Orange (Red only if BOTH are missing)
      pairedFlagGroups: [
        {
          name: 'Passport & Emirates ID',
          requireAllCells: true,  // true = all required cells in CW:CY & DA:DF (or DG:DP) must be filled; set to false if ANY filled cell counts as present
          primary: {
            name: 'Passport',
            flagCol: 'M',
            cols: ['CW:CY', 'DA:DF'],
            semiImportant: ['CZ']
          },
          secondary: {
            name: 'Emirates ID',
            flagCol: 'O',
            cols: ['DG:DP'],
            semiImportant: []
          }
        }
      ],

      // Cross-sheet required checkbox checks:
      // Matches evaluated "#" (Col A, including formulas like ='LLC Client Data'!A6) in LLC Client Data
      // against "#" (Col A, Row 2+) in LLC Client List.
      // Any row in LLC Client List with outlineUncheckedRed: true and an unticked Col I checkbox
      // returns RED for its matching "#" row in Col G of LLC Client Data, and gets a RED outline on Col I.
      externalCheckboxChecks: [
        {
          name: 'TL Requirement',
          targetFlagCol: 'G',          // Column in LLC Client Data forced RED if unchecked
          localIdCol: 'A',             // "#" column in LLC Client Data
          refSheetName: 'LLC Client List',
          refHeaderRows: 1,            // Data starts at Row 2 in LLC Client List
          refIdCol: 'A',               // "#" column in LLC Client List (supports formulas & values)
          refCheckboxCol: 'I',         // TL checkbox column in LLC Client List
          outlineUncheckedRed: true    // Red outline on unchecked Col I checkboxes + RED Col G on matching row
        }
      ],

      // EXPERIMENTAL: Toggle to false to disable the BG / BH / BI full-row red alert
      enableExperimentalDeclarationCheck: true,
      experimentalDeclarationRules: [
        { col: 'BG', expected: 'YES' },
        { col: 'BH', expected: 'YES' },
        { col: 'BI', expected: 'NO' }
      ]
    }
  ]
};

/*
 * Adds a custom menu to the Google Sheet for manual scans and counter refreshes.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('KYC Tools')
    .addItem('Manual Scan: Flag MISSING Cells', 'checkAllKYCRows')
    .addItem('Manual Refresh: Assignment Counters', 'updateAllAssignmentCounters')
    .addToUi();
}

/*
 * Runs automatically on manual edits or pastes in "FZCO Client Data",
 * "LLC Client Data", or referenced list sheets like "LLC Client List".
 */
function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();

  // Case 1: Edit happened on a primary data sheet (FZCO Client Data / LLC Client Data)
  const sheetConfig = CONFIG.SHEETS.find((s) => s.sheetName === sheetName);
  if (sheetConfig) {
    const startRow = e.range.getRow();
    const endRow = startRow + e.range.getNumRows() - 1;

    if (endRow > sheetConfig.headerRows) {
      if ((sheetConfig.externalCheckboxChecks || []).length > 0) {
        SpreadsheetApp.flush();
      }
      const firstDataRow = Math.max(startRow, sheetConfig.headerRows + 1);
      const numRows = endRow - firstDataRow + 1;
      processRowRange(sheet, sheetConfig, firstDataRow, numRows);
    }

    updateAllAssignmentCounters();
    return;
  }

  // Case 2: Edit happened on an external reference sheet (e.g., "LLC Client List")
  const ss = sheet.getParent();
  let flushedForExternal = false;

  CONFIG.SHEETS.forEach((cfg) => {
    (cfg.externalCheckboxChecks || []).forEach((check) => {
      if (check.refSheetName !== sheetName) return;

      const startRow = e.range.getRow();
      const endRow = startRow + e.range.getNumRows() - 1;
      if (endRow <= check.refHeaderRows) return;

      if (!flushedForExternal) {
        SpreadsheetApp.flush();
        flushedForExternal = true;
      }

      // Refresh red outlines on LLC Client List
      if (check.outlineUncheckedRed) {
        updateExternalCheckboxOutlines(ss, check);
      }

      // Sync matching row(s) in LLC Client Data using evaluated "#" (Col A)
      const firstRefRow = Math.max(startRow, check.refHeaderRows + 1);
      const numRefRows = endRow - firstRefRow + 1;
      syncExternalEditToDataSheet(ss, cfg, check, firstRefRow, numRefRows);
    });
  });
}

/*
 * Ready for future automation (Forms, API, Zapier/Make, scripts).
 * Attach an installable "On change" trigger to this function when you automate data entry.
 */
function onChange(e) {
  if (e && e.changeType === 'FORMAT') return;
  checkAllKYCRows();
}

/*
 * Scans all data rows from Row 6 downward across both "FZCO Client Data" and "LLC Client Data",
 * and refreshes external checkbox outlines (e.g., LLC Client List Col I).
 */
function checkAllKYCRows() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    SpreadsheetApp.flush(); // Ensure formula references (e.g., ='LLC Client Data'!A6) are evaluated

    CONFIG.SHEETS.forEach((sheetConfig) => {
      // Refresh red outlines on any external reference sheets (e.g., LLC Client List)
      (sheetConfig.externalCheckboxChecks || []).forEach((check) => {
        if (check.outlineUncheckedRed) {
          updateExternalCheckboxOutlines(ss, check);
        }
      });

      const sheet = ss.getSheetByName(sheetConfig.sheetName);
      if (!sheet) return;

      const lastRow = sheet.getLastRow();
      if (lastRow > sheetConfig.headerRows) {
        const numRows = lastRow - sheetConfig.headerRows;
        processRowRange(sheet, sheetConfig, sheetConfig.headerRows + 1, numRows);
      }
    });

    updateAllAssignmentCounters();
  } finally {
    lock.releaseLock();
  }
}

/*
 * Refreshes both the FZCO (E1) and LLC (I1) assignment counters on the "Info" sheet.
 */
function updateAllAssignmentCounters() {
  CONFIG.SHEETS.forEach((sheetConfig) => {
    updateSheetAssignmentCounter(sheetConfig);
  });
}

/*
 * Counts rows where Column D is filled and the checkbox in overrideGreenCol
 * (Column E) is unticked, then writes the total to counterCell on "Info".
 */
function updateSheetAssignmentCounter(sheetConfig) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = ss.getSheetByName(sheetConfig.sheetName);
  const infoSheet = ss.getSheetByName(CONFIG.INFO_SHEET_NAME);

  if (!dataSheet || !infoSheet) return;

  const startRow = sheetConfig.headerRows + 1;
  const lastRow = dataSheet.getLastRow();
  let pendingCount = 0;

  if (lastRow >= startRow) {
    const numRows = lastRow - startRow + 1;
    const colDIndex = columnLetterToIndex('D');
    const overrideIndex = columnLetterToIndex(sheetConfig.overrideGreenCol);
    const maxColToRead = Math.max(colDIndex, overrideIndex);

    const rows = dataSheet.getRange(startRow, 1, numRows, maxColToRead).getValues();

    rows.forEach((row) => {
      const colD = row[colDIndex - 1];
      const isCheckboxChecked = row[overrideIndex - 1] === true;

      if (!isCellEmpty(colD) && !isCheckboxChecked) {
        pendingCount++;
      }
    });
  }

  infoSheet.getRange(sheetConfig.counterCell).setValue(pendingCount);
}

/*
 * Builds a lookup map of evaluated "#" -> checkbox boolean (true/false) from an external sheet
 * (e.g., LLC Client List Col A -> Col I). Works with both literal values and formulas
 * (such as ='LLC Client Data'!A6).
 */
function buildExternalCheckboxMap(ss, check) {
  const statusMap = new Map();
  const refSheet = ss.getSheetByName(check.refSheetName);
  if (!refSheet) return statusMap;

  const startRow = check.refHeaderRows + 1;
  const lastRow = refSheet.getLastRow();
  if (lastRow < startRow) return statusMap;

  const idIdx = columnLetterToIndex(check.refIdCol);
  const cbIdx = columnLetterToIndex(check.refCheckboxCol);
  const maxCol = Math.max(idIdx, cbIdx);

  const values = refSheet.getRange(startRow, 1, lastRow - startRow + 1, maxCol).getValues();
  values.forEach((row) => {
    const idVal = row[idIdx - 1];
    const key = normalizeId(idVal);
    if (!key) return;
    const isChecked = row[cbIdx - 1] === true;

    // If outlineUncheckedRed is enabled, any unchecked row forces RED (false) for matching "#"
    if (check.outlineUncheckedRed && !isChecked) {
      statusMap.set(key, false);
      return;
    }

    // If multiple rows share the same "#", keep false if any row is unchecked
    if (statusMap.has(key) && statusMap.get(key) === false) {
      return;
    }
    statusMap.set(key, isChecked);
  });

  return statusMap;
}

/*
 * Applies a red outline to unchecked TL checkboxes (Col I) for all active "#" entries
 * in LLC Client List, and clears borders only on active checked rows.
 */
function updateExternalCheckboxOutlines(ss, check) {
  const refSheet = ss.getSheetByName(check.refSheetName);
  if (!refSheet) return;

  const startRow = check.refHeaderRows + 1;
  const lastRow = refSheet.getLastRow();
  if (lastRow < startRow) return;

  const numRows = lastRow - startRow + 1;
  const idIdx = columnLetterToIndex(check.refIdCol);
  const cbIdx = columnLetterToIndex(check.refCheckboxCol);
  const maxCol = Math.max(idIdx, cbIdx);

  const values = refSheet.getRange(startRow, 1, numRows, maxCol).getValues();

  // Group contiguous active rows that are checked (clear border) vs. unchecked (red outline)
  let currentMode = null; // 'CHECKED' | 'UNCHECKED' | null
  let blockStart = null;

  for (let i = 0; i <= values.length; i++) {
    const hasId = i < values.length && Boolean(normalizeId(values[i][idIdx - 1]));
    const isChecked = hasId && values[i][cbIdx - 1] === true;
    const nextMode = !hasId ? null : (isChecked ? 'CHECKED' : 'UNCHECKED');

    if (nextMode !== currentMode) {
      if (currentMode !== null && blockStart !== null) {
        const blockLen = startRow + i - blockStart;
        const targetRange = refSheet.getRange(blockStart, cbIdx, blockLen, 1);

        if (currentMode === 'CHECKED') {
          targetRange.setBorder(false, false, false, false, false, false);
        } else if (currentMode === 'UNCHECKED') {
          targetRange.setBorder(
            true,
            true,
            true,
            true,
            null,
            true,
            CONFIG.COLORS.RED,
            SpreadsheetApp.BorderStyle.SOLID_MEDIUM
          );
        }
      }

      currentMode = nextMode;
      blockStart = nextMode !== null ? startRow + i : null;
    }
  }
}

/**
 * When a user edits row(s) in LLC Client List, finds the matching "#" row(s) in
 * LLC Client Data and re-evaluates them immediately.
 */
function syncExternalEditToDataSheet(ss, sheetConfig, check, firstRefRow, numRefRows) {
  const refSheet = ss.getSheetByName(check.refSheetName);
  const dataSheet = ss.getSheetByName(sheetConfig.sheetName);
  if (!refSheet || !dataSheet) return;

  const refIdIdx = columnLetterToIndex(check.refIdCol);
  const editedIds = new Set();
  const refIdVals = refSheet.getRange(firstRefRow, refIdIdx, numRefRows, 1).getValues();
  refIdVals.forEach((r) => {
    const norm = normalizeId(r[0]);
    if (norm) {
      editedIds.add(norm);
    }
  });

  if (editedIds.size === 0) return;

  const dataStartRow = sheetConfig.headerRows + 1;
  const dataLastRow = dataSheet.getLastRow();
  if (dataLastRow < dataStartRow) return;

  const localIdIdx = columnLetterToIndex(check.localIdCol);
  const dataIds = dataSheet
    .getRange(dataStartRow, localIdIdx, dataLastRow - dataStartRow + 1, 1)
    .getValues();

  const matchedRows = [];
  dataIds.forEach((r, idx) => {
    const norm = normalizeId(r[0]);
    if (norm && editedIds.has(norm)) {
      matchedRows.push(dataStartRow + idx);
    }
  });

  matchedRows.forEach((rowNum) => {
    processRowRange(dataSheet, sheetConfig, rowNum, 1);
  });
}

/**
 * Evaluates a range of rows for a given sheet configuration and applies
 * Green override (preserving F:P signals and missing-cell Red/Orange flags),
 * Red experimental alert, standard Flag Groups, external checkbox checks,
 * and conditional Paired Groups.
 */
function processRowRange(sheet, sheetConfig, startRow, numRows) {
  const ss = sheet.getParent();
  const triggerIdx = columnLetterToIndex(sheetConfig.triggerCol);
  const overrideGreenIdx = columnLetterToIndex(sheetConfig.overrideGreenCol);
  const overrideExcludeIdx = expandColumnList(sheetConfig.overrideGreenExcludeCols || []);
  const overrideExcludeSet = new Set(overrideExcludeIdx);

  const groups = (sheetConfig.flagGroups || []).map((g) => ({
    flagIdx: columnLetterToIndex(g.flagCol),
    importantIdx: expandColumnList(g.important || []),
    semiImportantIdx: expandColumnList(g.semiImportant || [])
  }));

  const pairedGroups = (sheetConfig.pairedFlagGroups || []).map((p) => ({
    requireAllCells: p.requireAllCells !== false,
    primaryFlagIdx: columnLetterToIndex(p.primary.flagCol),
    primaryColsIdx: expandColumnList(p.primary.cols || []),
    primarySemiIdx: expandColumnList(p.primary.semiImportant || []),
    secondaryFlagIdx: columnLetterToIndex(p.secondary.flagCol),
    secondaryColsIdx: expandColumnList(p.secondary.cols || []),
    secondarySemiIdx: expandColumnList(p.secondary.semiImportant || [])
  }));

  const externalChecks = (sheetConfig.externalCheckboxChecks || []).map((check) => ({
    targetFlagIdx: columnLetterToIndex(check.targetFlagCol),
    localIdIdx: columnLetterToIndex(check.localIdCol),
    outlineUncheckedRed: check.outlineUncheckedRed === true,
    statusMap: buildExternalCheckboxMap(ss, check)
  }));

  const expRules = (sheetConfig.experimentalDeclarationRules || []).map((r) => ({
    colIdx: columnLetterToIndex(r.col),
    expected: r.expected.toUpperCase().trim()
  }));

  // Determine the rightmost column needed
  const allConfigCols = [
    triggerIdx,
    overrideGreenIdx,
    ...overrideExcludeIdx,
    ...groups.flatMap((g) => [g.flagIdx, ...g.importantIdx, ...g.semiImportantIdx]),
    ...pairedGroups.flatMap((p) => [
      p.primaryFlagIdx,
      ...p.primaryColsIdx,
      ...p.primarySemiIdx,
      p.secondaryFlagIdx,
      ...p.secondaryColsIdx,
      ...p.secondarySemiIdx
    ]),
    ...externalChecks.flatMap((c) => [c.targetFlagIdx, c.localIdIdx]),
    ...expRules.map((r) => r.colIdx)
  ];
  const maxCol = Math.max(sheet.getLastColumn(), ...allConfigCols);

  const range = sheet.getRange(startRow, 1, numRows, maxCol);
  const rowValues = range.getValues();
  const backgrounds = [];

  rowValues.forEach((row) => {
    const isGreenOverride = row[overrideGreenIdx - 1] === true;
    const isRowActive = !isCellEmpty(row[triggerIdx - 1]);

    // 1. If Column D is empty and Column E is unticked, clear all highlights on this row
    if (!isRowActive && !isGreenOverride) {
      backgrounds.push(Array(maxCol).fill(CONFIG.COLORS.DEFAULT));
      return;
    }

    // 2. EXPERIMENTAL CHECK (skipped if Col E green override is ticked):
    //    Full-row RED alert on unexpected YES/YES/NO values
    if (!isGreenOverride && sheetConfig.enableExperimentalDeclarationCheck) {
      const hasDeclarationViolation = expRules.some((rule) => {
        const val = row[rule.colIdx - 1];
        if (isCellEmpty(val)) return false; // Empty is fine
        return String(val).trim().toUpperCase() !== rule.expected;
      });

      if (hasDeclarationViolation) {
        backgrounds.push(Array(maxCol).fill(CONFIG.COLORS.RED));
        return;
      }
    }

    // 3. Standard row evaluation: start with default (transparent) backgrounds
    const rowBg = Array(maxCol).fill(CONFIG.COLORS.DEFAULT);

    groups.forEach((group) => {
      let missingImportant = false;
      let missingSemiImportant = false;

      // Check Important columns (RED)
      group.importantIdx.forEach((colIdx) => {
        if (isCellEmpty(row[colIdx - 1])) {
          missingImportant = true;
          rowBg[colIdx - 1] = CONFIG.COLORS.RED;
        }
      });

      // Check Semi-Important columns (ORANGE)
      group.semiImportantIdx.forEach((colIdx) => {
        if (isCellEmpty(row[colIdx - 1])) {
          missingSemiImportant = true;
          rowBg[colIdx - 1] = CONFIG.COLORS.ORANGE;
        }
      });

      // Set Flag Column color (Red > Orange > Green)
      if (missingImportant) {
        rowBg[group.flagIdx - 1] = CONFIG.COLORS.RED;
      } else if (missingSemiImportant) {
        rowBg[group.flagIdx - 1] = CONFIG.COLORS.ORANGE;
      } else {
        rowBg[group.flagIdx - 1] = CONFIG.COLORS.GREEN;
      }
    });

    // 4. External Checkbox Checks (e.g., LLC Client List Col I TL checkbox -> Col G Company flag)
    externalChecks.forEach((ext) => {
      const key = normalizeId(row[ext.localIdIdx - 1]);
      const isChecked = key !== '' && ext.statusMap.get(key) === true;

      if (!isChecked) {
        rowBg[ext.targetFlagIdx - 1] = CONFIG.COLORS.RED;
      }
    });

    // 5. Conditional Paired Flag Groups (LLC Passport [M] & Emirates ID [O])
    pairedGroups.forEach((pair) => {
      const isPrimaryPresent = pair.requireAllCells
        ? pair.primaryColsIdx.every((colIdx) => !isCellEmpty(row[colIdx - 1]))
        : pair.primaryColsIdx.some((colIdx) => !isCellEmpty(row[colIdx - 1]));

      const isSecondaryPresent = pair.requireAllCells
        ? pair.secondaryColsIdx.every((colIdx) => !isCellEmpty(row[colIdx - 1]))
        : pair.secondaryColsIdx.some((colIdx) => !isCellEmpty(row[colIdx - 1]));

      if (isPrimaryPresent && isSecondaryPresent) {
        // Both present -> both GREEN (semi-important columns like CZ do not block Green)
        rowBg[pair.primaryFlagIdx - 1] = CONFIG.COLORS.GREEN;
        rowBg[pair.secondaryFlagIdx - 1] = CONFIG.COLORS.GREEN;
      } else if (isPrimaryPresent && !isSecondaryPresent) {
        // M present (Green) & O absent -> O ORANGE (+ missing O cells ORANGE)
        rowBg[pair.primaryFlagIdx - 1] = CONFIG.COLORS.GREEN;
        rowBg[pair.secondaryFlagIdx - 1] = CONFIG.COLORS.ORANGE;
        pair.secondaryColsIdx.forEach((colIdx) => {
          if (isCellEmpty(row[colIdx - 1])) {
            rowBg[colIdx - 1] = CONFIG.COLORS.ORANGE;
          }
        });
      } else if (!isPrimaryPresent && !isSecondaryPresent) {
        // Both absent -> both RED (+ missing cells in both ranges RED)
        rowBg[pair.primaryFlagIdx - 1] = CONFIG.COLORS.RED;
        rowBg[pair.secondaryFlagIdx - 1] = CONFIG.COLORS.RED;
        pair.primaryColsIdx.forEach((colIdx) => {
          if (isCellEmpty(row[colIdx - 1])) {
            rowBg[colIdx - 1] = CONFIG.COLORS.RED;
          }
        });
        pair.secondaryColsIdx.forEach((colIdx) => {
          if (isCellEmpty(row[colIdx - 1])) {
            rowBg[colIdx - 1] = CONFIG.COLORS.RED;
          }
        });
      } else {
        // M absent & O present (Green) -> M ORANGE (+ missing M cells ORANGE)
        rowBg[pair.primaryFlagIdx - 1] = CONFIG.COLORS.ORANGE;
        rowBg[pair.secondaryFlagIdx - 1] = CONFIG.COLORS.GREEN;
        pair.primaryColsIdx.forEach((colIdx) => {
          if (isCellEmpty(row[colIdx - 1])) {
            rowBg[colIdx - 1] = CONFIG.COLORS.ORANGE;
          }
        });
      }
    });

    // 6. GREEN ROW OVERRIDE: If Column E is TRUE, turn every column GREEN except:
    //    - Excluded columns (F:P), which keep their Red / Orange / Green signals
    //    - Any monitored column flagged RED or ORANGE for missing data
    if (isGreenOverride) {
      for (let colIdx = 1; colIdx <= maxCol; colIdx++) {
        const currentBg = rowBg[colIdx - 1];
        const isMissingFlag = currentBg === CONFIG.COLORS.RED || currentBg === CONFIG.COLORS.ORANGE;
        if (!overrideExcludeSet.has(colIdx) && !isMissingFlag) {
          rowBg[colIdx - 1] = CONFIG.COLORS.GREEN;
        }
      }
    }

    backgrounds.push(rowBg);
  });

  // Apply all background updates in a single batch call for speed
  range.setBackgrounds(backgrounds);
}

/**
 * Normalizes an evaluated "#" ID value (including formula results) so numbers and
 * strings (e.g., 50 vs "50") always match, while ignoring empty values, 0 from
 * blank-cell references, and spreadsheet formula errors.
 */
function normalizeId(value) {
  if (isCellEmpty(value) || value === 0) return '';
  const str = String(value).trim();
  if (!str || str === '0') return '';
  if (/^#(REF!|N\/A|VALUE!|NAME\?|DIV\/0!|NUM!|NULL!)$/i.test(str) || /^Err:/i.test(str)) {
    return '';
  }
  return str;
}

/**
 * Expands a list of column letters and ranges (e.g., ['CW:CY', 'DA:DF']) into 1-based column indices.
 */
function expandColumnList(colList) {
  const indices = [];
  colList.forEach((entry) => {
    if (entry.includes(':')) {
      const [startLetter, endLetter] = entry.split(':');
      const startIdx = columnLetterToIndex(startLetter);
      const endIdx = columnLetterToIndex(endLetter);
      for (let i = startIdx; i <= endIdx; i++) {
        indices.push(i);
      }
    } else {
      indices.push(columnLetterToIndex(entry));
    }
  });
  return indices;
}

/**
 * Checks whether a cell is blank, whitespace-only, or an unchecked checkbox.
 */
function isCellEmpty(value) {
  if (CONFIG.TREAT_UNCHECKED_AS_EMPTY && value === false) {
    return true;
  }
  return value === null || value === undefined || String(value).trim() === '';
}

/**
 * Converts a column letter (e.g., 'D', 'CW', 'DP') to its 1-based column number.
 */
function columnLetterToIndex(letter) {
  let col = 0;
  const clean = letter.toUpperCase().trim();
  for (let i = 0; i < clean.length; i++) {
    col = col * 26 + (clean.charCodeAt(i) - 64);
  }
  return col;
}
