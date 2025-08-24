package firstsample;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.math.BigDecimal;
import java.text.SimpleDateFormat;
import java.util.Date;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class PracticeDataDriven {

	public static void main(String[] args) throws IOException {
		File file = new File("D:\\data1\\firstdatadriven1.xlsx");
		FileInputStream fs = new FileInputStream(file);
		Workbook book = new XSSFWorkbook(fs);

		Sheet sheet = book.getSheet("Sheet1");
		int NumberOfRows = sheet.getPhysicalNumberOfRows();
		for (int i = 0; i < NumberOfRows; i++) {
			Row row = sheet.getRow(i);
			int numberOfCells = row.getPhysicalNumberOfCells();
			for (int j = 0; j < numberOfCells; j++) {
				Cell cell = row.getCell(j);
				CellType celltype = cell.getCellType();

				switch (celltype) {
				case STRING:

					String cellValue = cell.getStringCellValue();
					System.out.print(cellValue + "\t");

					break;

				case NUMERIC:
					if (DateUtil.isCellDateFormatted(cell)) {
						Date date = cell.getDateCellValue();
						SimpleDateFormat simpledate = new SimpleDateFormat("dd/mm/yyyy");
						String format = simpledate.format(date);
						System.out.print(format + "\t");

					} else {
						double numericCellValue = cell.getNumericCellValue();
						BigDecimal bigDecimal = BigDecimal.valueOf(numericCellValue);
						String string = bigDecimal.toString();
						System.out.print(string + "/t");

					}
					break;
				default:
					System.out.print("invalid cell type");
					break;
				
				}

			}
			System.out.println();

		}
	}

}
