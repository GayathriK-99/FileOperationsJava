package newExcelExample;

import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.sl.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class newExcelExample {

	private static final String NUMERIC = null;
	private static final String STRING = null;

	public static void main(String[] args) {
		
		// Create a new workbook
		 XSSFWorkbook workbook = new XSSFWorkbook();

		 // Create a sheet
		 XSSFSheet sheet = workbook.createSheet("Sheet1");
		 
		 // to create row title 
		 	XSSFRow headerRow = sheet.createRow(0);
	        headerRow.createCell(0).setCellValue("Name");
	        headerRow.createCell(1).setCellValue("Age");
	        headerRow.createCell(2).setCellValue("Email");
	        
	        
	        XSSFRow row1 = sheet.createRow(1);
	        row1.createCell(0).setCellValue("John Doe");
	        row1.createCell(1).setCellValue("30");
	        row1.createCell(2).setCellValue("John@test.com");
	        
	        XSSFRow row2 = sheet.createRow(2);
	        row2.createCell(0).setCellValue("John Doe");
	        row2.createCell(1).setCellValue("28");
	        row2.createCell(2).setCellValue("John@test.com");
	        
	        XSSFRow row3 = sheet.createRow(3);
	        row3.createCell(0).setCellValue("Bob Smith");
	        row3.createCell(1).setCellValue("35");
	        row3.createCell(2).setCellValue("Jacky@example.com");
	        
	        XSSFRow row4 = sheet.createRow(4);
	        row4.createCell(0).setCellValue("Swapnil");
	        row4.createCell(1).setCellValue("37");
	        row4.createCell(2).setCellValue("Swapnil@example.com");
	        
	        for (int i = 0; i < 4; i++) {
	            sheet.autoSizeColumn(i);
	        }
	        
	        System.out.println("Writing all the data from the excel ");
	        
	        
	        try (FileOutputStream fileOut = new FileOutputStream("Sheet1.xlsx")) {
	            workbook.write(fileOut);
	            System.out.println("Excel file created successfully: sheet1.xlsx");
	        } catch (IOException e) {
	            e.printStackTrace();
	        } finally {
	            try {
	                workbook.close();
	            } catch (IOException e) {
	                e.printStackTrace();
	            }
	        }
	        
	        System.out.println("Reading all the data from the excel ");
	        
	        for (Row row : sheet) {
                for (Cell cell : row) {
                    switch (cell.getCellType()) {
                        case STRING:
                            System.out.print(cell.getStringCellValue() + "\t");
                            break;
                        case NUMERIC:
                            System.out.print(cell.getNumericCellValue() + "\t");
                            break;
                        default:
                            System.out.print("?\t"); // for other data types
                    }
                }
                System.out.println(); // new line after each row
            }
	}

}
