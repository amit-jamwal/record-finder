(function createExcelModule(global) {
  "use strict";

  let workbookRef = null;

  /**
   * Converts any SheetJS cell value into a stable display/search string.
   * @param {*} value
   * @returns {string}
   */
  function cellToString(value) {
    if (value === null || value === undefined) {
      return "";
    }

    if (value instanceof Date) {
      return value.toISOString();
    }

    return String(value).trim();
  }

  /**
   * Reads a selected file as an ArrayBuffer while reporting file-read progress.
   * @param {File} file
   * @param {(progress: {phase: string, percent: number}) => void} onProgress
   * @returns {Promise<ArrayBuffer>}
   */
  function readFileBuffer(file, onProgress) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();

      reader.onprogress = (event) => {
        if (event.lengthComputable) {
          onProgress({ phase: "Reading file", percent: Math.round((event.loaded / event.total) * 45) });
        }
      };

      reader.onerror = () => reject(reader.error || new Error("Unable to read the selected file."));
      reader.onload = () => resolve(reader.result);
      reader.readAsArrayBuffer(file);
    });
  }

  /**
   * Builds display headers from the first non-empty worksheet row.
   * @param {Array} matrix
   * @returns {{headers: string[], firstDataRow: number}}
   */
  function getSheetHeaders(matrix) {
    const headerRowIndex = matrix.findIndex((row) => row.map(cellToString).some((value) => value !== ""));
    if (headerRowIndex === -1) {
      return { headers: [], firstDataRow: 0 };
    }

    const headers = matrix[headerRowIndex].map((value, index) => cellToString(value) || `Column ${index + 1}`);
    return { headers, firstDataRow: headerRowIndex + 1 };
  }

  /**
   * Copies sheet headers into workbook-level column positions.
   * @param {string[]} target
   * @param {string[]} headers
   */
  function addWorkbookHeaders(target, headers) {
    for (let index = 0; index < headers.length; index += 1) {
      if (!target[index]) {
        target[index] = headers[index] || `Column ${index + 1}`;
      }
    }
  }

  /**
   * Parses workbook sheets into row records with worksheet headers preserved.
   * The first non-empty row of each sheet is treated as that sheet's header row.
   * @param {File} file
   * @param {(progress: {phase: string, percent: number}) => void} onProgress
   * @returns {Promise<{rows: Array, headers: string[], sheetCount: number, fileName: string}>}
   */
  async function importWorkbook(file, onProgress = () => {}) {
    if (!global.XLSX) {
      throw new Error("SheetJS is not available. Check js/vendor/xlsx.full.min.js.");
    }

    onProgress({ phase: "Starting import", percent: 2 });
    const buffer = await readFileBuffer(file, onProgress);

    onProgress({ phase: "Parsing workbook", percent: 50 });
    await new Promise((resolve) => setTimeout(resolve, 0));

    workbookRef = global.XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      dense: true
    });

    const rows = [];
    const workbookHeaders = [];
    const sheetNames = workbookRef.SheetNames || [];
    const sheetCount = sheetNames.length;

    for (let sheetIndex = 0; sheetIndex < sheetNames.length; sheetIndex += 1) {
      const sheetName = sheetNames[sheetIndex];
      const sheet = workbookRef.Sheets[sheetName];
      const matrix = global.XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        defval: "",
        blankrows: false,
        raw: false
      });

      const { headers, firstDataRow } = getSheetHeaders(matrix);
      const sheetColumnCount = matrix
        .slice(firstDataRow)
        .reduce((max, row) => Math.max(max, row.length), headers.length);
      const sheetHeaders = Array.from({ length: sheetColumnCount }, (_, index) => headers[index] || `Column ${index + 1}`);
      addWorkbookHeaders(workbookHeaders, sheetHeaders);

      for (let rowIndex = firstDataRow; rowIndex < matrix.length; rowIndex += 1) {
        const values = matrix[rowIndex].map(cellToString);
        if (values.every((value) => value === "")) {
          continue;
        }

        const columnCount = Math.max(sheetHeaders.length, values.length);
        const cells = Array.from({ length: columnCount }, (_, index) => ({
          header: sheetHeaders[index] || `Column ${index + 1}`,
          index,
          value: values[index] || ""
        }));

        rows.push({
          id: rows.length,
          sheet: sheetName,
          rowNumber: rowIndex + 1,
          cells,
          haystack: `${sheetName} ${cells.map((cell) => `${cell.header} ${cell.value}`).join(" ")}`.toLowerCase()
        });
      }

      const percent = 50 + Math.round(((sheetIndex + 1) / Math.max(sheetCount, 1)) * 45);
      onProgress({ phase: `Indexing ${sheetName}`, percent });
      await new Promise((resolve) => setTimeout(resolve, 0));
    }

    onProgress({ phase: "Workbook parsed", percent: 95 });
    return { rows, headers: workbookHeaders, sheetCount, fileName: file.name };
  }

  /**
   * Releases SheetJS workbook references held by this module.
   */
  function clearWorkbook() {
    workbookRef = null;
  }

  global.ExcelImporter = Object.freeze({
    importWorkbook,
    clearWorkbook
  });

  global.SecurityGuards?.onCleanup(clearWorkbook);
})(window);
