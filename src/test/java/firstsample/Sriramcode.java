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

	public class Sriramcode {
		public static void main(String[] args) throws IOException {
			File file = new File("D:\\\\data1\\\\firstdatadriven1.xlsx");
		    FileInputStream fis=new FileInputStream(file);
		    Workbook workbook = new XSSFWorkbook(fis);
			Sheet sheet = workbook.getSheet("Sheet1");
				int physicalNumberOfRows = sheet.getPhysicalNumberOfRows();
				for (int i = 0; i <physicalNumberOfRows ; i++) {
				Row row = sheet.getRow(i);
				if (row==null) {
					continue;
				}
				int physicalNumberOfCells = row.getPhysicalNumberOfCells();
				for (int j = 0; j <physicalNumberOfCells; j++) {
					Cell cell = row.getCell(j);
					if (cell==null) {
						continue;
					}
					CellType cellType = cell.getCellType();
					switch (cellType) {
					case STRING:
						String stringCellValue = cell.getStringCellValue();
						System.out.print(stringCellValue +"|");
						continue;
					case NUMERIC:
						if (DateUtil.isCellDateFormatted(cell)) {
							SimpleDateFormat sdf= new SimpleDateFormat("YYYY-MM-DD");
							String format = sdf.format(cell.getDateCellValue());
							System.out.print(format + "|");
						}
						double numericCellValue = cell.getNumericCellValue();
						long nv=(long)numericCellValue;
						System.out.print(nv + "|");
						continue;
						case BOOLEAN:
						boolean booleanCellValue = cell.getBooleanCellValue();
						System.out.println(booleanCellValue+"|");
						continue;
						case BLANK:
						//byte errorCellValue = cell.getErrorCellValue();
					//	System.out.println(errorCellValue+"|");
						System.out.print("BLANK | ");
						continue;
						default:
						System.out.println("unknown");
						break;
					}
					}
				System.out.println();
				}
		}
	}
