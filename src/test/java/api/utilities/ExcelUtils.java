package api.utilities;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

/**
 * Simple Excel helper for reading/writing .xlsx files.
 * NOTE: row and column indexes are 0-based (same as POI).
 */
public class ExcelUtils {

    private final String filePath;
    private Workbook workbook;

    // Constructor required by your DataProviders: ExcelUtils(String)
    public ExcelUtils(String filePath) throws IOException {
        this.filePath = filePath;
        try (FileInputStream fis = new FileInputStream(filePath)) {
            this.workbook = new XSSFWorkbook(fis);
        }
    }

    // Returns total number of rows (lastRowNum is 0-based so add 1).
    public int getRowCount(String sheetName) {
        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) return 0;
        return sheet.getLastRowNum() + 1;
    }

    // Returns number of cells in the provided row (rowNum is 0-based).
    public int getCellCount(String sheetName, int rowNum) {
        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) return 0;
        Row row = sheet.getRow(rowNum);
        if (row == null) return 0;
        short lastCellNum = row.getLastCellNum(); // -1 if no cells
        return (lastCellNum < 0) ? 0 : lastCellNum;
    }

    // Returns cell value as String (handles string, numeric, date, boolean, formula)
    public String getCellData(String sheetName, int rowNum, int colNum) {
        DataFormatter formatter = new DataFormatter();
        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) return "";
        Row row = sheet.getRow(rowNum);
        if (row == null) return "";
        Cell cell = row.getCell(colNum);
        if (cell == null) return "";
        return formatter.formatCellValue(cell);
    }

    // Set cell value and save workbook back to disk
    public void setCellData(String sheetName, int rowNum, int colNum, String value) throws IOException {
        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) sheet = workbook.createSheet(sheetName);

        Row row = sheet.getRow(rowNum);
        if (row == null) row = sheet.createRow(rowNum);

        Cell cell = row.getCell(colNum);
        if (cell == null) cell = row.createCell(colNum);

        cell.setCellValue(value);

        // write back to file
        try (FileOutputStream fos = new FileOutputStream(filePath)) {
            workbook.write(fos);
        }
    }

    // Close workbook resources
    public void close() throws IOException {
        if (workbook != null) {
            workbook.close();
            workbook = null;
        }
    }

    // Just in case; not a substitute for explicit close()
    @Override
    protected void finalize() throws Throwable {
        try {
            if (workbook != null) {
                workbook.close();
            }
        } finally {
            super.finalize();
        }
    }
}
