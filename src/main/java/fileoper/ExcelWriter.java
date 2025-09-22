package fileoper;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelWriter {

	public static void main(String[] args) throws IOException{
		
		Workbook wb = new XSSFWorkbook();
		
		Sheet sheet = wb.createSheet("sheet1");
		
		Row headerRow = sheet.createRow(0);
		headerRow.createCell(0).setCellValue("Name");
		headerRow.createCell(1).setCellValue("Age");
		headerRow.createCell(2).setCellValue("Email");
		
		Object[][] data = {
				{"John Doe", 30, "john@test.com"},
				{"Jane Doe", 28, "john@test.com"},
				{"Bob Smith", 35, "jacky@example.com"},
	            {"Swapnil", 37, "swapnil@example.com"}
		};
		
		int rowNum = 1;
		for(Object[] rowData : data) {
			
			Row row = sheet.createRow(rowNum++);
			
			row.createCell(0).setCellValue((String) rowData[0]);
			
			Cell ageCell = row.createCell(1);
		    Object ageObj = rowData[1];
		    
		    if (ageObj instanceof Number) {
		        ageCell.setCellValue(((Number) ageObj).doubleValue()); 
		    } else {
		        ageCell.setCellValue(String.valueOf(ageObj)); 
		    }
			
		    row.createCell(2).setCellValue((String) rowData[2]);
		}
		
		FileOutputStream fileOut = new FileOutputStream(new File("ExcelData2.xlsx"));
		wb.write(fileOut);
		fileOut.close();
		wb.close();
		
		System.out.println("Excel File Created Successfully");
	}

}
