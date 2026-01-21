// const XLSX = require("xlsx");
const XLSX = require("xlsx-js-style");
const path = require("path");
const fs = require("fs");

const { getUniqueFileName } = require("../FileNameFormat");
const {
  createWorksheetFromData,
  applyColumnFormats,
} = require("./XlsxGenerationHelpers");

const XLSX_COMPRESSION = true;

async function generateXlsx(fileName, data) {
  try {
    const outputDir = "public/files/XLSX";

    // Ensure the output directory exists
    fs.mkdirSync(outputDir, { recursive: true });

    fileName = getUniqueFileName(outputDir, `${fileName}.xlsx`);

    const filePath = path.join(outputDir, fileName);

    const workbook = XLSX.utils.book_new();

    data.forEach((sheet, index) => {
      const sheetData = sheet.SheetData;
      const columnInfo = sheetData.ColumnInfo;
      const rowData = sheetData.Data;
      const merges = sheetData.Merges;

      // Create worksheet with all cell processing handled internally
      const worksheet = createWorksheetFromData(columnInfo, rowData, merges);

      // Apply column formatting based on Type
      applyColumnFormats(worksheet, columnInfo, rowData.length);

      XLSX.utils.book_append_sheet(
        workbook,
        worksheet,
        sheet.SheetName || "Sheet " + (index + 1)
      );
    });

    XLSX.writeFile(workbook, filePath, {
      compression: XLSX_COMPRESSION,
      bookType: "xlsx",
      type: "binary",
      cellStyles: true,
    });

    return {
      ResponseCode: 1000,
      ResponseMessage: "XLSX Generated successfully!",
      Results: filePath,
    };
  } catch (error) {
    console.error(error);
    return {
      ResponseCode: 2054,
      ResponseMessage: "XLSX Generated failed. Please try again!",
    };
  }
}

module.exports = {
  generateXlsx,
};
