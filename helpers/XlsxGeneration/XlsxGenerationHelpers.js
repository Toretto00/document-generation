const { utils } = require("xlsx");

//Creates a worksheet from column info and row data
function createWorksheetFromData(columnInfo, rowData, merges) {
  // Create header row
  const headers = columnInfo.map((col) => col.DisplayName);

  // Process data rows (plain values only for aoa)
  const rows = rowData.map((row) => {
    return columnInfo.map((col) => {
      const value = row[col.ColumnName];
      return formatCellValue(value, col.Type);
    });
  });

  // Create worksheet from array of arrays
  const aoa = [headers, ...rows];
  const worksheet = utils.aoa_to_sheet(aoa);

  // Apply special cell types (hyperlinks, etc.)
  applyCellTypes(worksheet, columnInfo, rowData);

  // Apply merged cells
  if (merges && merges.length > 0) {
    applyMerges(worksheet, merges, columnInfo);
  }

  return worksheet;
}

/**
 * Parse and apply merge ranges to the worksheet
 * Supports multiple formats: Range, Start/End, Row/Col indices, ColumnName based
 */
function applyMerges(worksheet, merges, columnInfo) {
  const mergeRanges = [];

  // Create column name to index map
  const columnMap = {};
  columnInfo.forEach((col, index) => {
    columnMap[col.ColumnName] = index;
    columnMap[col.DisplayName] = index;
  });

  merges.forEach((merge) => {
    let startRow, startCol, endRow, endCol;

    if (merge.Range) {
      // Format 1: A1 range notation like "A1:C3"
      const range = utils.decode_range(merge.Range);
      startRow = range.s.r;
      startCol = range.s.c;
      endRow = range.e.r;
      endCol = range.e.c;
    } else if (merge.Start && merge.End) {
      // Format 2: Start/End A1 notation
      const start = utils.decode_cell(merge.Start);
      const end = utils.decode_cell(merge.End);
      startRow = start.r;
      startCol = start.c;
      endRow = end.r;
      endCol = end.c;
    } else if (merge.StartColumn && merge.EndColumn) {
      // Format 3: ColumnName based (most flexible)
      startCol = columnMap[merge.StartColumn];
      endCol = columnMap[merge.EndColumn];
      startRow = merge.StartRow; // 0 = header, 1+ = data rows
      endRow = merge.EndRow;

      if (startCol === undefined || endCol === undefined) {
        console.warn("Invalid column name in merge:", merge);
        return;
      }
    } else if (
      merge.StartRow !== undefined &&
      merge.StartCol !== undefined &&
      merge.EndRow !== undefined &&
      merge.EndCol !== undefined
    ) {
      // Format 4: Row/Column indices
      startRow = merge.StartRow;
      startCol = merge.StartCol;
      endRow = merge.EndRow;
      endCol = merge.EndCol;
    } else {
      console.warn("Invalid merge format:", merge);
      return;
    }

    // Validate range
    if (startRow > endRow || startCol > endCol) {
      console.warn("Invalid merge range (start > end):", merge);
      return;
    }

    mergeRanges.push({
      s: { r: startRow, c: startCol },
      e: { r: endRow, c: endCol },
    });
  });

  if (mergeRanges.length > 0) {
    worksheet["!merges"] = mergeRanges;
  }
}

//Apply special cell types like hyperlinks and colored text
function applyCellTypes(worksheet, columnInfo, rowData) {
  rowData.forEach((row, rowIndex) => {
    columnInfo.forEach((col, colIndex) => {
      const value = row[col.ColumnName];
      const cellAddress = utils.encode_col(colIndex) + (rowIndex + 2); // +2 for 1-indexed + header
      const cell = worksheet[cellAddress];

      if (!cell) return;

      // Handle colored text objects (can be used with any type)
      // Format: { Text: "value", Color: "#RRGGBB" }
      if (typeof value === "object" && value !== null && value.Color) {
        const hexColor = value.Color.replace("#", "");
        cell.s = {
          font: {
            color: { rgb: hexColor.toUpperCase() },
          },
        };
      }

      switch (col.Type) {
        case "hyperlink":
          if (typeof value === "object" && value !== null) {
            cell.l = {
              Target: value.Url || "",
              Tooltip: value.Tooltip || value.Text || "",
            };
          }
          break;

        // Add new special types here:
        // case 'image':
        //   handleImage(worksheet, cell, cellAddress, value)
        //   break

        // case 'formula':
        //   cell.f = value.Formula
        //   break

        default:
          break;
      }
    });
  });
}

function formatCellValue(value, type) {
  if (value === null || value === undefined) return "";

  switch (type) {
    case "number":
    case "currency":
    case "percentage":
      return Number(value);
    case "date":
      return new Date(value);
    case "special":
      // Strip non-numeric characters and convert to number
      const numericValue = String(value).replace(/\D/g, "");
      return numericValue ? Number(numericValue) : value;
    case "hyperlink":
      if (typeof value === "object" && value !== null) {
        return value.Text || value.Url || "";
      }
      return String(value);
    case "ordered_list":
      // Format array as numbered list: "1. item1\n\n2. item2\n\n3. item3"
      if (Array.isArray(value)) {
        return value
          .map((item, index) => `${index + 1}. ${String(item || "")}`)
          .join("\n\n");
      }
      // If it's already a string, return as is
      return String(value);
    case "unordered_list":
      // Format array as bullet list: "• item1\n\n• item2\n\n• item3"
      if (Array.isArray(value)) {
        return value.map((item) => `• ${String(item || "")}`).join("\n\n");
      }
      return String(value);
    case "string":
    default:
      // Support colored text object: { Text: "value", Color: "#RRGGBB" }
      if (typeof value === "object" && value !== null && value.Text) {
        return value.Text;
      }
      return String(value);
  }
}

function applyColumnFormats(worksheet, columnInfo, rowCount) {
  // Set column widths based on DisplayName length (minimum 10)
  worksheet["!cols"] = columnInfo.map((col) => {
    let minWidth = 12;

    // Adjust minimum width based on format type
    switch (col.Type) {
      case "special":
        if (col.SpecialType === "phone") minWidth = 16;
        else if (col.SpecialType === "ssn") minWidth = 14;
        else if (col.SpecialType === "zipCode+4") minWidth = 12;
        break;
      case "currency":
        minWidth = 15;
        break;
      case "date":
        minWidth = 12;
        break;
      case "ordered_list":
      case "unordered_list":
        // Lists need more width to display content properly
        minWidth = 40;
        break;
    }

    return { wch: Math.max(col.DisplayName.length + 2, minWidth) };
  });

  // Apply cell type formatting for each column
  columnInfo.forEach((col, colIndex) => {
    const colLetter = utils.encode_col(colIndex);

    for (let rowIndex = 1; rowIndex <= rowCount; rowIndex++) {
      const cellAddress = colLetter + (rowIndex + 1); // +1 for header row
      const cell = worksheet[cellAddress];

      if (!cell) continue;

      switch (col.Type) {
        case "number":
          cell.t = "n";
          cell.z = col.Format || "0";
          break;

        case "date":
          cell.t = "n";
          cell.v = dateToExcelSerial(cell.v);
          cell.z = col.Format || "mm/dd/yyyy";
          break;

        case "string":
          cell.t = "s";
          cell.z = "@";
          break;

        case "currency":
          cell.t = "n";
          // Ensure value is a number
          if (typeof cell.v === "string") {
            cell.v = Number(cell.v.replace(/[^0-9.-]/g, "")) || 0;
          }
          const currencySymbol = col.Symbol || "$";
          const currencyDecimals = col.DecimalPlaces ?? 2;
          const currencyDecimalFormat =
            currencyDecimals > 0 ? "." + "0".repeat(currencyDecimals) : "";
          // Check if symbol is standard ($, €, £, ¥) - place before number
          // Otherwise place after number (like VND, USD text)
          const standardSymbols = ["$", "€", "£", "¥", "₫", "₹", "₽", "₩"];
          if (standardSymbols.includes(currencySymbol)) {
            cell.z =
              col.Format || `${currencySymbol}#,##0${currencyDecimalFormat}`;
          } else {
            // For text-based currency codes (VND, USD, EUR, etc.), place after number
            cell.z =
              col.Format || `#,##0${currencyDecimalFormat} "${currencySymbol}"`;
          }
          break;

        case "percentage":
          cell.t = "n";
          const percentDecimals = col.DecimalPlaces ?? 2;
          const percentDecimalFormat =
            percentDecimals > 0 ? "." + "0".repeat(percentDecimals) : "";
          // Note: Excel percentage expects decimal value (0.25 = 25%)
          cell.z = col.Format || `0${percentDecimalFormat}%`;
          break;

        case "special":
          const specialFormat = col.SpecialType || col.Format;

          // Convert string value to number for all special formats
          if (typeof cell.v === "string") {
            cell.v = Number(cell.v.replace(/\D/g, "")) || 0;
          }
          cell.t = "n";

          switch (specialFormat) {
            case "zipCode":
              cell.z = "00000";
              break;
            case "zipCode+4":
              cell.z = "00000\\-0000";
              break;
            case "phone":
              cell.z = col.Format || "[<=9999999]###-####;(###) ###-####";
              break;
            case "ssn":
              cell.z = "000\\-00\\-0000";
              break;
            default:
              cell.t = "s";
              cell.z = "@";
              break;
          }
          break;

        case "ordered_list":
        case "unordered_list":
          // Lists are formatted as strings with line breaks
          cell.t = "s";
          cell.z = "@";
          break;

        default:
          break;
      }
    }
  });
}

// Helper function to convert Date to Excel serial number
function dateToExcelSerial(date) {
  if (date instanceof Date) {
    // Excel epoch starts at 1900-01-01, but has a leap year bug (day 60 = Feb 29, 1900)
    const excelEpoch = new Date(1899, 11, 30); // Dec 30, 1899
    const msPerDay = 24 * 60 * 60 * 1000;
    return (date - excelEpoch) / msPerDay;
  }
  return date;
}

module.exports = {
  formatCellValue,
  applyColumnFormats,
  createWorksheetFromData,
};
