package firstsample;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.text.SimpleDateFormat;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class DataDrivennew {
	
	public static void main(String[] args) throws IOException {
		File file = new File("D:\\data1\\firstdatadriven1.xlsx");
		FileInputStream fis = new FileInputStream(file);
		Workbook book = new XSSFWorkbook(fis);
		Sheet sheet = book.getSheet("Sheet1");
		int rows = sheet.getPhysicalNumberOfRows();
		for (int i = 0; i < rows; i++) {
			Row row = sheet.getRow(i);
			int cells = row.getPhysicalNumberOfCells();
			for (int j = 0; j < cells; j++) {
				Cell cell = row.getCell(j);
				CellType cellType = cell.getCellType();
				switch (cellType) {
				case STRING:
					String string = cell.getStringCellValue();
					System.out.print(string + "|");
					continue;
				case NUMERIC:
					if (DateUtil.isCellDateFormatted(cell)) {
						SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-DD");
						String format = sdf.format(cell.getDateCellValue());
						System.out.print(format + "|");
					}
					double numericCellValue = cell.getNumericCellValue();
					long numericvalue = (long)numericCellValue;
					System.out.print(numericvalue + "|");
					continue;
				case BOOLEAN:
					boolean booleanCellValue = cell.getBooleanCellValue();
					System.out.println(booleanCellValue);
				case BLANK:
					byte errorCellValue = cell.getErrorCellValue();
					System.out.print(errorCellValue + "|");
					continue;
					
				default:
					System.out.print("unknown");
					break;
				}
			}
			System.out.println();
		}
	}

}
