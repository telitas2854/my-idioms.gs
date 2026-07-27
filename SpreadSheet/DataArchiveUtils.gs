/**
 * Utility functions for archiving and mapping spreadsheet table data.
 */
const DataArchiveUtils = {
  /**
   * Retrieves header names and their 1-based column indexes from a given table range.
   * Stops reading headers when an empty column name is encountered.
   *
   * @param {GoogleAppsScript.Spreadsheet.Range} tableRange - The range containing the table.
   * @returns {Array<{name: string, columnNumber: number}>} An array of objects containing header names and column numbers.
   */
  getHeaderIndexes: function (tableRange) {
    const headers = [];
    for (const value of tableRange.getValues()[0]) {
      if (value === "") {
        break;
      }
      headers.push(value);
    }
    return headers.map((headerName, index) => ({
      name: String(headerName),
      columnNumber: index + 1,
    }));
  },
  /**
   * Retrieves header names and their 1-based column indexes as an object dictionary.
   *
   * @param {GoogleAppsScript.Spreadsheet.Range} tableRange - The range containing the table.
   * @returns {Object.<string, {columnNumber: number}>} An object keyed by header name.
   */
  getHeaderIndexesAsObject: function (tableRange) {
    return Object.assign(
      {},
      ...DataArchiveUtils.getHeaderIndexes(tableRange).map((headerIndex) => ({
        [headerIndex.name]: {
          columnNumber: headerIndex.columnNumber,
        },
      })),
    );
  },

  /**
   * Maps matching header names between a source range and a destination range.
   *
   * @param {GoogleAppsScript.Spreadsheet.Range} sourceTableRange - The source table range.
   * @param {GoogleAppsScript.Spreadsheet.Range} destinationTableRange - The destination table range.
   * @returns {Array<{name: string, sourceColumnNumber: number, destinationColumnNumber: (number|null)}>} Array of mapped column indexes.
   */
  mapTableHeaders: function (sourceTableRange, destinationTableRange) {
    const sourceHeaders = DataArchiveUtils.getHeaderIndexes(sourceTableRange);
    const destinationHeaders = DataArchiveUtils.getHeaderIndexes(
      destinationTableRange,
    );
    const headerMappings = sourceHeaders.map((header) => ({
      name: header.name,
      sourceColumnNumber: header.columnNumber,
      destinationColumnNumber: (() => {
        const destHeader = destinationHeaders.find(
          (destHeader) => destHeader.name === header.name,
        );
        return destHeader === undefined ? null : destHeader.columnNumber;
      })(),
    }));
    return headerMappings;
  },

  /**
   * Maps matching header names between source and destination ranges as an object dictionary.
   *
   * @param {GoogleAppsScript.Spreadsheet.Range} sourceTableRange - The source table range.
   * @param {GoogleAppsScript.Spreadsheet.Range} destinationTableRange - The destination table range.
   * @returns {Object.<string, {sourceColumnNumber: number, destinationColumnNumber: (number|null)}>} An object keyed by header name.
   */
  mapTableHeadersAsObject: function (sourceTableRange, destinationTableRange) {
    return Object.assign(
      {},
      ...DataArchiveUtils.mapTableHeaders(
        sourceTableRange,
        destinationTableRange,
      ).map((headerMapping) => ({
        [headerMapping.name]: {
          sourceColumnNumber: headerMapping.sourceColumnNumber,
          destinationColumnNumber: headerMapping.destinationColumnNumber,
        },
      })),
    );
  },

  /**
   * @typedef {Object} ColumnOption
   * @property {'cell'|'content'} copyType - The copy method to use for this specific column.
   */
  /**
   * @typedef {Object} RecordAction
   * @property {number} number - The 1-based row number within the source table range (must be >= 2).
   * @property {'move'|'copy'} action - Action to perform on the row.
   * @property {Object.<string, *>} [addColumns] - Additional key-value pairs to insert or update. (Must only be specified if options.addColumns is provided).
   */
  /**
   * @typedef {Object} ArchiveOptions
   * @property {string[]} [selectColumns] - Columns to include (mutually exclusive with excludeColumns).
   * @property {string[]} [excludeColumns] - Columns to exclude (mutually exclusive with selectColumns).
   * @property {string[]} [addColumns] - Names of additional columns to append.
   * @property {string[]} [keyColumns] - Columns used to match and update existing records.
   * @property {'top'|'bottom'} [insertLocation='top'] - Where to insert new records.
   * @property {Object.<string, ColumnOption>} [columnOptions] - Column-specific options.
   */

  /**
   * Archives records from a source table to a destination table based on specified actions and options.
   *
   * @param {GoogleAppsScript.Spreadsheet.Range} sourceTableRange - The source table range.
   * @param {RecordAction[]} [recordActions=[]] - List of actions to perform per row.
   * @param {GoogleAppsScript.Spreadsheet.Range} destinationTableRange - The destination table range.
   * @param {'cell'|'content'} copyType - Default copy method ('cell' copies formatting, 'content' copies values only).
   * @param {ArchiveOptions} [options={}] - Additional archive options.
   */
  archiveTableRecords: function (
    sourceTableRange,
    recordActions = [],
    destinationTableRange,
    copyType,
    options = {},
  ) {
    /*---- validate arguments ----*/
    if ([undefined, null].includes(sourceTableRange)) {
      throw new TypeError(
        `sourceTableRange is an invalid type : ${typeof sourceTableRange}`,
      );
    }
    if (!Array.isArray(recordActions)) {
      throw new TypeError(
        `recordActions must be Object[] : ${typeof recordActions}`,
      );
    }
    if ([undefined, null].includes(destinationTableRange)) {
      throw new TypeError(
        `destinationTableRange is an invalid type : ${typeof destinationTableRange}`,
      );
    }
    if (!["cell", "content"].includes(copyType)) {
      throw new RangeError(
        `copyType must be 'cell' or 'content' : ${copyType}`,
      );
    }
    const copyCellValue = (sourceCell, destinationCell, copyType) => {
      switch (copyType) {
        case "cell":
          sourceCell.copyTo(destinationCell);
          return;
        case "content":
          destinationCell.setValue(sourceCell.getValue());
          return;
        default:
          throw new RangeError(
            `copyType must be 'cell' or 'content' : ${copyType}`,
          );
      }
    };
    const unknownOptions = Object.keys(options).filter(
      (key) =>
        ![
          "selectColumns",
          "excludeColumns",
          "addColumns",
          "keyColumns",
          "insertLocation",
          "columnOptions",
        ].includes(key),
    );
    if (unknownOptions.length > 0) {
      throw new RangeError(
        `Unknown options specified: ${unknownOptions.join(", ")}`,
      );
    }
    if (
      options.selectColumns !== undefined &&
      options.excludeColumns !== undefined
    ) {
      throw new Error(
        "Parameters options.selectColumns and options.excludeColumns are mutually exclusive",
      );
    }
    if (!(options instanceof Object)) {
      throw new TypeError(`options is an invalid type : ${typeof options}`);
    }
    const selectColumns = options.selectColumns ?? [];
    if (
      !Array.isArray(selectColumns) ||
      !selectColumns.every((e) => typeof e === "string")
    ) {
      throw new TypeError(
        `options.selectColumns must be string[] : ${typeof selectColumns}`,
      );
    }
    const excludeColumns = options.excludeColumns ?? [];
    if (
      !Array.isArray(excludeColumns) ||
      !excludeColumns.every((e) => typeof e === "string")
    ) {
      throw new TypeError(
        `options.excludeColumns must be string[] : ${typeof excludeColumns}`,
      );
    }
    const keyColumns = options.keyColumns ?? [];
    if (
      !Array.isArray(keyColumns) ||
      !keyColumns.every((e) => typeof e === "string")
    ) {
      throw new TypeError(`keyColumns must be string[] : ${typeof keyColumns}`);
    }
    const addColumns = options.addColumns ?? [];
    if (
      !Array.isArray(addColumns) ||
      !addColumns.every((e) => typeof e === "string")
    ) {
      throw new TypeError(
        `options.addColumns must be string[] : ${typeof addColumns}`,
      );
    }
    const maxRowNumber = sourceTableRange.getNumRows();
    recordActions.forEach((recAct) => {
      if (!Number.isInteger(recAct.number) || recAct.number < 2) {
        throw new RangeError(
          `recordActions[].number must be 2 or greater : ${recAct.number}`,
        );
      }
      if (recAct.number > maxRowNumber) {
        throw new RangeError(
          `recordActions[].number = ${recAct.number} is exceeds the row count of sourceTableRange = ${maxRowNumber}`,
        );
      }
      if (!["move", "copy"].includes(recAct.action)) {
        throw new RangeError(
          `recordActions[].action must be 'move' or 'copy' : ${recAct.action}`,
        );
      }
      if (addColumns.length === 0 && recAct.addColumns !== undefined) {
        throw new Error(
          "recordActions[].addColumns must not be specified when options.addColumns is not specified",
        );
      } else if (addColumns.length > 0) {
        if (!(recAct.addColumns instanceof Object)) {
          throw new TypeError(
            `recAct.addColumns must be Object : ${typeof recAct.addColumns}`,
          );
        }
        const unknownAddColumns = Object.keys(recAct.addColumns).filter(
          (key) => !addColumns.includes(key),
        );
        if (unknownAddColumns.length > 0) {
          throw new TypeError(
            `Keys in recordActions[].addColumns must be included in ${addColumns.join(", ")}: ${unknownAddColumns.join(", ")}`,
          );
        }
        const missingAddColumns = addColumns.filter(
          (column) => !Object.keys(recAct.addColumns).includes(column),
        );
        if (missingAddColumns.length > 0) {
          throw new TypeError(
            `recordActions[].addColumns members missing: ${missingAddColumns.join(", ")}`,
          );
        }
      }
    });
    const insertLocation = options.insertLocation ?? "top";
    if (!["top", "bottom"].includes(insertLocation)) {
      throw new RangeError(
        `options.insertLocation must be 'top' or 'bottom' : ${options.insertLocation}`,
      );
    }
    const columnOptions = options.columnOptions ?? {};
    Object.keys(columnOptions).forEach((name) => {
      const columnOption = columnOptions[name];
      const unknowncolumnOptions = Object.keys(columnOption).filter(
        (key) => !["copyType"].includes(key),
      );
      if (unknowncolumnOptions.length > 0) {
        throw new RangeError(
          `Unknown columnOptions specified: ${unknowncolumnOptions.join(", ")}`,
        );
      }
      if (!["cell", "content"].includes(columnOption.copyType)) {
        throw new RangeError(
          `copyType must be 'cell' or 'content' : ${columnOption.copyType}`,
        );
      }
    });
    const sourceTableSheet = sourceTableRange.getSheet();
    const destinationTableSheet = destinationTableRange.getSheet();
    if (sourceTableSheet === destinationTableSheet) {
      throw new Error(
        `sourceTableSheet and destinationTableSheet must not be identical : ${sourceTableSheet.getName()}`,
      );
    }
    if (recordActions.length === 0) {
      return;
    }
    const headerMapping = DataArchiveUtils.mapTableHeaders(
      sourceTableRange,
      destinationTableRange,
    );
    const sourceHeaderNames = headerMapping.map(
      (headerMapping) => headerMapping.name,
    );
    const unknownSelectColumns = selectColumns.filter(
      (columnName) => !sourceHeaderNames.includes(columnName),
    );
    if (unknownSelectColumns.length > 0) {
      throw new RangeError(
        `Unknown columns specified in options.selectColumns: ${unknownSelectColumns.join(", ")}`,
      );
    }
    const unknownExcludeColumns = excludeColumns.filter(
      (columnName) => !sourceHeaderNames.includes(columnName),
    );
    if (unknownExcludeColumns.length > 0) {
      throw new RangeError(
        `Unknown columns specified in options.excludeColumns: ${unknownExcludeColumns.join(", ")}`,
      );
    }
    const unknownKeyColumns = keyColumns.filter(
      (columnName) =>
        !sourceHeaderNames.includes(columnName) &&
        !addColumns.includes(columnName),
    );
    if (unknownKeyColumns.length > 0) {
      throw new RangeError(
        `Unknown columns specified in options.keyColumns: ${unknownKeyColumns.join(", ")}`,
      );
    }
    const unknownColumnOptionColumns = Object.keys(columnOptions).filter(
      (columnName) =>
        !sourceHeaderNames.includes(columnName) &&
        !addColumns.includes(columnName),
    );
    if (unknownColumnOptionColumns.length > 0) {
      throw new RangeError(
        `Unknown columns specified in options.columnOptions: ${unknownColumnOptionColumns.join(", ")}`,
      );
    }
    const activeHeaderMappings = headerMapping
      .filter(
        (headerMapping) =>
          selectColumns.length === 0 ||
          selectColumns.includes(headerMapping.name),
      )
      .filter(
        (headerMapping) =>
          excludeColumns.length === 0 ||
          !excludeColumns.includes(headerMapping.name),
      );
    const activeSourceHeaderNames = activeHeaderMappings.map(
      (headerMapping) => headerMapping.name,
    );
    const missingKeyColumns = keyColumns.filter(
      (columnName) =>
        !activeSourceHeaderNames.includes(columnName) &&
        !addColumns.includes(columnName),
    );
    if (missingKeyColumns.length > 0) {
      throw new RangeError(
        `Key columns missing: ${missingKeyColumns.join(", ")}`,
      );
    }
    const unmappedHeaders = activeHeaderMappings
      .filter((mapping) => mapping.destinationColumnNumber === null)
      .map((mapping) => mapping.name);
    if (unmappedHeaders.length > 0) {
      throw new Error(
        `No matching destination headers found for:${unmappedHeaders.join(", ")}`,
      );
    }
    const conflictAddColumns = activeHeaderMappings
      .filter((mapping) => addColumns.includes(mapping.name))
      .map((mapping) => mapping.name);
    if (conflictAddColumns.length > 0) {
      throw new Error(
        `option.addColumns conflicts with copying columns :${conflictAddColumns.join(", ")}`,
      );
    }
    const destinationHeaderIndexes = DataArchiveUtils.getHeaderIndexesAsObject(
      destinationTableRange,
    );
    const unmappedAddColumns = addColumns.filter(
      (columnName) =>
        !Object.keys(destinationHeaderIndexes).includes(columnName),
    );
    if (unmappedAddColumns.length > 0) {
      throw new Error(
        `No matching destination headers found for:${unmappedAddColumns.join(", ")}`,
      );
    }
    /*---- main logic ----*/
    const keyMappings = activeHeaderMappings.filter((headerMapping) =>
      keyColumns.includes(headerMapping.name),
    );
    const notKeyMappings = activeHeaderMappings.filter(
      (headerMapping) => !keyColumns.includes(headerMapping.name),
    );
    const recActWithKeysInfos =
      keyColumns.length === 0
        ? []
        : recordActions.map((recAct) => ({
            recordAction: recAct,
            keyValues: (() => {
              const srcRec = sourceTableSheet
                .getRange(
                  sourceTableRange.getRow() - 1 + recAct.number,
                  sourceTableRange.getColumn(),
                  1,
                  sourceTableRange.getNumColumns(),
                )
                .getValues()[0];
              return keyColumns.map((key) => {
                return addColumns.includes(key)
                  ? recAct.addColumns[key]
                  : srcRec[
                      keyMappings.find(
                        (headerMapping) => headerMapping.name === key,
                      ).sourceColumnNumber - 1
                    ];
              });
            })(),
          }));
    const destinationKeyValuesWithHeader =
      keyColumns.length === 0
        ? []
        : destinationTableRange
            .getValues()
            .map((row) =>
              [].concat(
                ...keyColumns.map((key) => [
                  row[destinationHeaderIndexes[key].columnNumber - 1],
                ]),
              ),
            );
    const updateInfos =
      keyColumns.length === 0
        ? []
        : recActWithKeysInfos
            .map((recActWithKeyInfo) => {
              const sourceKey = recActWithKeyInfo.keyValues;
              const destkeyRowNum = destinationKeyValuesWithHeader
                .slice(1)
                .findIndex((destKey) =>
                  destKey.every((value, index) =>
                    value instanceof Date && sourceKey[index] instanceof Date
                      ? value.getTime() === sourceKey[index].getTime()
                      : value === sourceKey[index],
                  ),
                );
              return {
                recordAction: recActWithKeyInfo.recordAction,
                destinationKeyRowNumber:
                  destkeyRowNum === -1 ? null : 2 + destkeyRowNum,
              };
            })
            .filter((info) => info.destinationKeyRowNumber !== null);
    updateInfos.forEach((info) => {
      const recAct = info.recordAction;
      const destinationKeyRowNumber = info.destinationKeyRowNumber;
      notKeyMappings.forEach((headerMapping) => {
        const sourceCell = sourceTableSheet.getRange(
          sourceTableRange.getRow() - 1 + recAct.number,
          sourceTableRange.getColumn() - 1 + headerMapping.sourceColumnNumber,
        );
        const destinationCell = destinationTableSheet.getRange(
          destinationTableRange.getRow() - 1 + destinationKeyRowNumber,
          destinationTableRange.getColumn() -
            1 +
            headerMapping.destinationColumnNumber,
        );
        copyCellValue(
          sourceCell,
          destinationCell,
          columnOptions[headerMapping.name]?.copyType ?? copyType,
        );
      });
      if (recAct.addColumns !== undefined) {
        Object.keys(recAct.addColumns).forEach((key) => {
          const destinationCell = destinationTableSheet.getRange(
            destinationTableRange.getRow() - 1 + destinationKeyRowNumber,
            destinationTableRange.getColumn() -
              1 +
              destinationHeaderIndexes[key].columnNumber,
          );
          destinationCell.setValue(recAct.addColumns[key]);
        });
      }
    });
    const updateActionRecNumbers = updateInfos.map(
      (info) => info.recordAction.number,
    );
    const insertActions = recordActions.filter(
      (recAct) => !updateActionRecNumbers.includes(recAct.number),
    );
    if (insertActions.length > 0) {
      const insertLocationRow =
        destinationTableRange.getRow() +
        (insertLocation === "bottom"
          ? destinationTableRange.getNumRows() - 1
          : 0) +
        1;
      destinationTableSheet.insertRows(insertLocationRow, insertActions.length);
      insertActions.forEach((recAct, index) => {
        const destinationRowNumber = insertLocationRow + index;
        activeHeaderMappings.forEach((headerMapping) => {
          const sourceCell = sourceTableSheet.getRange(
            sourceTableRange.getRow() - 1 + recAct.number,
            sourceTableRange.getColumn() - 1 + headerMapping.sourceColumnNumber,
          );
          const destinationCell = destinationTableSheet.getRange(
            destinationRowNumber,
            destinationTableRange.getColumn() -
              1 +
              headerMapping.destinationColumnNumber,
          );
          copyCellValue(
            sourceCell,
            destinationCell,
            columnOptions[headerMapping.name]?.copyType ?? copyType,
          );
        });
        if (recAct.addColumns !== undefined) {
          Object.keys(recAct.addColumns).forEach((key) => {
            const destinationCell = destinationTableSheet.getRange(
              destinationRowNumber,
              destinationTableRange.getColumn() -
                1 +
                destinationHeaderIndexes[key].columnNumber,
            );
            destinationCell.setValue(recAct.addColumns[key]);
          });
        }
      });
    }
    recordActions
      .filter((recAct) => recAct.action === "move")
      .map((recAct) => recAct.number)
      .sort((a, b) => a - b)
      .reverse()
      .forEach((rowNum) =>
        sourceTableSheet.deleteRow(sourceTableRange.getRow() - 1 + rowNum),
      );
  },

  /**
   * Prepends text content from a source cell to a destination cell with an optional header and separator.
   * Clears the source cell after successful archiving.
   *
   * @param {GoogleAppsScript.Spreadsheet.Range} sourceCell - The single source cell range.
   * @param {GoogleAppsScript.Spreadsheet.Range} destinationCell - The single destination cell range.
   * @param {string} [header] - Optional header label to prepend before the content.
   * @param {string} [separator=""] - Separator string between the new entry and existing log content.
   * @throws {TypeError} If arguments are not of expected types.
   * @throws {Error} If source and destination cells are identical.
   */
  archiveCellText: function (
    sourceCell,
    destinationCell,
    header,
    separator = "",
  ) {
    /* validate arguments */
    if ([undefined, null].includes(sourceCell)) {
      throw new TypeError(
        `sourceCell is an invalid type : ${typeof sourceCell}`,
      );
    }
    if ([undefined, null].includes(destinationCell)) {
      throw new TypeError(
        `destinationCell is an invalid type : ${typeof destinationCell}`,
      );
    }
    if (header !== undefined && typeof header !== "string") {
      throw new TypeError(`header must be string : ${typeof header}`);
    }
    if (typeof separator !== "string") {
      throw new TypeError(`separator must be string : ${typeof separator}`);
    }
    if (
      sourceCell.getSheet().getName() ===
        destinationCell.getSheet().getName() &&
      sourceCell.getRow() === destinationCell.getRow() &&
      sourceCell.getColumn() === destinationCell.getColumn()
    ) {
      throw new Error(
        `sourceCell and destinationCell must not be identical : ${sourceCell.getSheet().getName()}.${sourceCell.getA1Notation()}`,
      );
    }
    const newContent = sourceCell.getValue();
    const contentLog = destinationCell.getValue();
    if (newContent === "") {
      return;
    }
    destinationCell.setValue(
      [header, newContent]
        .concat(contentLog === "" ? [] : [separator, contentLog])
        .filter((content) => ![undefined, null].includes(content))
        .join("\n"),
    );
    sourceCell.clearContent();
  },
};
