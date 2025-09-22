package fileoper;



import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelReader {

	public static void main(String[] args) throws IOException {
		
		FileInputStream file = new FileInputStream(new File("ExcelData2.xlsx"));
		Workbook wb = new XSSFWorkbook(file);
		Sheet sheet = wb.getSheetAt(0);
		
		
		for (Row row : sheet ) {
			for (Cell cell : row) {
				switch (cell.getCellType()) {
					case STRING:
						System.out.print(cell.getStringCellValue()+"\t");
						break;
					case NUMERIC:
                        if (DateUtil.isCellDateFormatted(cell)) {
                            System.out.print(cell.getDateCellValue());
                        } else {
                            System.out.print((int) cell.getNumericCellValue()+"\t"); 
                        }
                        break;
				default:
					break;
						
				}
			}
			
			System.out.println();
		}
		
		file.close();
		wb.close();
	}

}