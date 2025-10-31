package canaraUtilites;

import java.io.FileInputStream;
import java.io.FileOutputStream;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class CanaraExcelUtilites {

    private static Workbook workbook;
    private static Sheet sheet;
    private static String filePath;

    // Set Excel file and sheet
    public static void setExcelFile(String path, String sheetName) {
        try {
            filePath = path;
            FileInputStream fis = new FileInputStream(path);
            workbook = new XSSFWorkbook(fis);
            sheet = workbook.getSheet(sheetName);
            fis.close();
        } catch (Exception e) {
            e.printStackTrace();
        }
    }

    // Get number of rows (excluding header)
    public static int getRowCount() {
        return sheet.getLastRowNum(); // Assumes first row is header
    }

    // Read cell data
    @SuppressWarnings("deprecation")
    public static String getCellData(int rowNum, int colNum) {
        try {
            Row row = sheet.getRow(rowNum);
            if (row == null) return "";
            Cell cell = row.getCell(colNum);
            if (cell == null) return "";
            cell.setCellType(CellType.STRING);
            return cell.getStringCellValue();
        } catch (Exception e) {
            e.printStackTrace();
            return "";
        }
    }

    // Write cell data
    public static void setCellData(String value, int rowNum, int colNum) {
        try {
            Row row = sheet.getRow(rowNum);
            if (row == null) row = sheet.createRow(rowNum);

            Cell cell = row.getCell(colNum);
            if (cell == null) cell = row.createCell(colNum);

            cell.setCellValue(value);

            FileOutputStream fos = new FileOutputStream(filePath);
            workbook.write(fos);
            fos.close();
        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}
