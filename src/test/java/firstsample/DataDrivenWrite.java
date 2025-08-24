package firstsample;

import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class DataDrivenWrite {
	
	public static void main(String[] args) throws IOException {
		
		Workbook book = new XSSFWorkbook();
		
		Sheet sheet = book.createSheet("Employees");
		
		Row rows = sheet.createRow(0);
		rows.createCell(0).setCellValue("Id");
		rows.createCell(1).setCellValue("Name");
		rows.createCell(2).setCellValue("job");
		
		
		Row rows1 = sheet.createRow(1);
		rows1.createCell(0).setCellValue(12);
		rows1.createCell(1).setCellValue("vikram");
		rows1.createCell(2).setCellValue("Tester");
		
		
		for (int i = 0; i < 3; i++) {
			sheet.autoSizeColumn(i);
			
		}
		FileOutputStream fos = new FileOutputStream("D:\\data2\\Employess.xlsx");
	book.write(fos);
	book.close();
	System.out.println("sheet created");
	
	}

}
