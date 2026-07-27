/**
 * @fileoverview Test suite for verifying the `DataArchiveUtils` library functionality.
 * Executes automated unit tests for data archiving, column mapping, and record updates across
 * multiple sheet layout patterns (identical, expanded, and reduced column configurations).
 */

/**
 * Configuration object defining initial sheet settings, coordinates, and mock data for tests.
 * @type {Object.<string, {row: number, column: number, data: Array<Array<string>>, backgroundColor?: string}>}
 */
const testSheetInfos = {
  source: {
    row: 2,
    column: 5,
    data: [
      ["COL_1", "COL_2", "COL_3", "COL_4", "COL_5"],
      [
        "value_1_3",
        "value_2_3",
        "value_3_3_up",
        "value_4_3_up",
        "value_5_3_up",
      ],
      [
        "value_1_4",
        "value_2_4",
        "value_3_4_up",
        "value_4_4_up",
        "value_5_4_up",
      ],
      ["value_1_6", "value_2_6", "value_3_6", "value_4_6", "value_5_6"],
      ["value_1_7", "value_2_7", "value_3_7", "value_4_7", "value_5_7"],
    ],
    backgroundColor: "#f4cccc",
  },
  dest_same: {
    row: 3,
    column: 4,
    data: [
      ["COL_4", "COL_2", "COL_1", "COL_3", "COL_5"],
      ["value_4_1", "value_2_1", "value_1_1", "value_3_1", "value_5_1"],
      ["value_4_2", "value_2_2", "value_1_2", "value_3_2", "value_5_2"],
      ["value_4_3", "value_2_3", "value_1_3", "value_3_3", "value_5_3"],
      ["value_4_4", "value_2_4", "value_1_4", "value_3_4", "value_5_4"],
      ["value_4_5", "value_2_5", "value_1_5", "value_3_5", "value_5_5"],
    ],
  },
  dest_expanded: {
    row: 4,
    column: 3,
    data: [
      ["COL_4", "COL_2", "COL_6", "COL_1", "COL_5", "COL_3"],
      [
        "value_4_1",
        "value_2_1",
        "value_6_1",
        "value_1_1",
        "value_5_1",
        "value_3_1",
      ],
      [
        "value_4_2",
        "value_2_2",
        "value_6_2",
        "value_1_2",
        "value_5_2",
        "value_3_2",
      ],
      [
        "value_4_3",
        "value_2_3",
        "value_6_3",
        "value_1_3",
        "value_5_3",
        "value_3_3",
      ],
      [
        "value_4_4",
        "value_2_4",
        "value_6_4",
        "value_1_4",
        "value_5_4",
        "value_3_4",
      ],
      [
        "value_4_5",
        "value_2_5",
        "value_6_5",
        "value_1_5",
        "value_5_5",
        "value_3_5",
      ],
    ],
  },
  dest_shrinked: {
    row: 5,
    column: 2,
    data: [
      ["COL_4", "COL_2", "COL_1", "COL_3"],
      ["value_4_1", "value_2_1", "value_1_1", "value_3_1"],
      ["value_4_2", "value_2_2", "value_1_2", "value_3_2"],
      ["value_4_3", "value_2_3", "value_1_3", "value_3_3"],
      ["value_4_4", "value_2_4", "value_1_4", "value_3_4"],
      ["value_4_5", "value_2_5", "value_1_5", "value_3_5"],
    ],
  },
  cell_text_test: {
    row: 1,
    column: 1,
    data: [["new log", "old log 1\nold log 2"]],
  },
};

/**
 * Re-initializes the active spreadsheet environment by deleting existing test sheets
 * and populating fresh ones based on `testSheetInfos`.
 */
function setupEnvironment_() {
  const ss = SpreadsheetApp.getActive();

  Object.keys(testSheetInfos).forEach((sheetName) => {
    let sheet = ss.getSheetByName(sheetName);
    if (sheet !== null) {
      ss.deleteSheet(sheet);
    }
    sheet = ss.insertSheet(sheetName);

    const info = testSheetInfos[sheetName];
    const dataRange = sheet.getRange(
      info.row,
      info.column,
      info.data.length,
      info.data[0].length,
    );
    dataRange.setValues(info.data);
    dataRange.setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      "#000000",
      SpreadsheetApp.BorderStyle.SOLID,
    );

    sheet
      .getRange(
        dataRange.getRow(),
        dataRange.getColumn(),
        1,
        dataRange.getNumColumns(),
      )
      .setFontWeight("bold");

    if (info.backgroundColor) {
      dataRange.setBackground(info.backgroundColor);
    }
  });
}

/**
 * Tests header mapping utility methods (`mapTableHeaders` and `mapTableHeadersAsObject`)
 * across all destination sheet patterns starting with 'dest'.
 */
function test_headerUtilities() {
  const ss = SpreadsheetApp.getActive();
  const srcRange = getRangeBySheetInfo_(ss, "source");
  Object.keys(testSheetInfos)
    .filter((key) => key.startsWith("dest"))
    .forEach((key) => {
      const destRange = getRangeBySheetInfo_(ss, key);
      console.log(`--- Pattern: ${key} ---`);
      console.log(
        "mapTableHeaders:",
        DataArchiveUtils.mapTableHeaders(srcRange, destRange),
      );
      console.log(
        "mapTableHeadersAsObject:",
        DataArchiveUtils.mapTableHeadersAsObject(srcRange, destRange),
      );
    });
}

/**
 * Tests record archiving by inserting new records at the top (`insertLocation: 'top'`)
 * across all destination sheet patterns.
 */
function test_archiveRecords_basicInsertToTop() {
  setupEnvironment_();
  const ss = SpreadsheetApp.getActive();
  const srcRange = getRangeBySheetInfo_(ss, "source");
  Object.keys(testSheetInfos)
    .filter((key) => key.startsWith("dest"))
    .forEach((key) => {
      const destRange = getRangeBySheetInfo_(ss, key);
      const recordActions = getSampleRecordActions_(srcRange);
      console.log(`--- Pattern: ${key} ---`);
      const options = Object.assign(
        {},
        key === "dest_shrinked"
          ? {
              excludeColumns: ["COL_5"],
            }
          : {},
      );
      DataArchiveUtils.archiveTableRecords(
        srcRange,
        recordActions,
        destRange,
        "cell",
        options,
      );
    });
}

/**
 * Tests record archiving by appending new records at the bottom (`insertLocation: 'bottom'`)
 * across all destination sheet patterns.
 */
function test_archiveRecords_basicInsertToBottom() {
  setupEnvironment_();
  const ss = SpreadsheetApp.getActive();
  const srcRange = getRangeBySheetInfo_(ss, "source");
  Object.keys(testSheetInfos)
    .filter((key) => key.startsWith("dest"))
    .forEach((key) => {
      const destRange = getRangeBySheetInfo_(ss, key);
      const recordActions = getSampleRecordActions_(srcRange);
      console.log(`--- Pattern: ${key} ---`);
      const options = Object.assign(
        { insertLocation: "bottom" },
        key === "dest_shrinked"
          ? {
              excludeColumns: ["COL_5"],
            }
          : {},
      );
      DataArchiveUtils.archiveTableRecords(
        srcRange,
        recordActions,
        destRange,
        "cell",
        options,
      );
    });
}

/**
 * Tests key-matched record updates with content-only copying (`copyType: 'content'`)
 * across all destination sheet patterns.
 */
function test_archiveRecords_updateByKey_contentOnly() {
  setupEnvironment_();
  const ss = SpreadsheetApp.getActive();
  const srcRange = getRangeBySheetInfo_(ss, "source");
  Object.keys(testSheetInfos)
    .filter((key) => key.startsWith("dest"))
    .forEach((key) => {
      const destRange = getRangeBySheetInfo_(ss, key);
      const recordActions = getSampleRecordActions_(srcRange);
      console.log(`--- Pattern: ${key} ---`);
      const options = Object.assign(
        { keyColumns: ["COL_1", "COL_2"] },
        key === "dest_shrinked"
          ? {
              excludeColumns: ["COL_5"],
            }
          : {},
      );
      DataArchiveUtils.archiveTableRecords(
        srcRange,
        recordActions,
        destRange,
        "content",
        options,
      );
    });
}

/**
 * Tests key-matched record updates while dynamically injecting additional columns (`addColumns`)
 * specifically for expanded sheet layouts (`dest_expanded`).
 */
function test_archiveRecords_updateByKey_addColumns() {
  setupEnvironment_();
  const ss = SpreadsheetApp.getActive();
  const srcRange = getRangeBySheetInfo_(ss, "source");
  Object.keys(testSheetInfos)
    .filter((key) => key === "dest_expanded")
    .forEach((key) => {
      const destRange = getRangeBySheetInfo_(ss, key);
      const recordActions = srcRange
        .getValues()
        .slice(1)
        .map((_, index) => ({
          number: 2 + index,
          action: "copy",
          addColumns: {
            COL_6: `value_6_${3 + index}`,
          },
        }));
      console.log(`--- Pattern: ${key} ---`);
      const options = Object.assign(
        { keyColumns: ["COL_1", "COL_2"], addColumns: ["COL_6"] },
        key === "dest_shrinked"
          ? {
              excludeColumns: ["COL_5"],
            }
          : {},
      );
      DataArchiveUtils.archiveTableRecords(
        srcRange,
        recordActions,
        destRange,
        "cell",
        options,
      );
    });
}

/**
 * Tests key-matched record updates with specific per-column options (`columnOptions`).
 */
function test_archiveRecords_updateByKey_withColumnOptions() {
  setupEnvironment_();
  const ss = SpreadsheetApp.getActive();
  const srcRange = getRangeBySheetInfo_(ss, "source");
  Object.keys(testSheetInfos)
    .filter((key) => key.startsWith("dest"))
    .forEach((key) => {
      const destRange = getRangeBySheetInfo_(ss, key);
      const recordActions = srcRange
        .getValues()
        .slice(1)
        .map((_, index) => ({
          number: 2 + index,
          action: "copy",
        }));
      console.log(`--- Pattern: ${key} ---`);
      const options = Object.assign(
        {
          keyColumns: ["COL_1", "COL_2"],
          columnOptions: {
            COL_2: { copyType: "content" },
            COL_5: { copyType: "content" },
          },
        },
        key === "dest_shrinked"
          ? {
              excludeColumns: ["COL_5"],
            }
          : {},
      );
      DataArchiveUtils.archiveTableRecords(
        srcRange,
        recordActions,
        destRange,
        "cell",
        options,
      );
    });
}

/**
 * Tests individual cell text prepending/archiving (`archiveCellText`).
 */
function test_archiveCellText() {
  setupEnvironment_();
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName("cell_text_test");

  const srcCell = sheet.getRange("A1");
  const destCell = sheet.getRange("B1");

  DataArchiveUtils.archiveCellText(srcCell, destCell, "* HEAD *", "----");
}

/**
 * Helper function to retrieve a sheet range corresponding to predefined sheet info.
 * @private
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} spreadsheet - The active spreadsheet instance.
 * @param {string} sheetName - Target sheet name defined in `testSheetInfos`.
 * @returns {GoogleAppsScript.Spreadsheet.Range} The range covering the sheet data.
 */
function getRangeBySheetInfo_(spreadsheet, sheetName) {
  const info = testSheetInfos[sheetName];
  return spreadsheet
    .getSheetByName(sheetName)
    .getRange(info.row, info.column, info.data.length, info.data[0].length);
}

/**
 * Helper function to generate default record action objects from a source table range.
 * @private
 * @param {GoogleAppsScript.Spreadsheet.Range} sourceTableRange - Source data range.
 * @returns {Array<{number: number, action: string}>} Array of record action objects.
 */
function getSampleRecordActions_(sourceTableRange) {
  return sourceTableRange
    .getValues()
    .slice(1)
    .map((_, index) => ({
      number: 2 + index,
      action: "copy",
    }));
}
