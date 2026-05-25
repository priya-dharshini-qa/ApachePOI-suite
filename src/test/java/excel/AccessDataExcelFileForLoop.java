package excel;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class AccessDataExcelFileForLoop {

	public static void main(String[] args) throws IOException {
		// TODO Auto-generated method stub
		String EXCEL_FILE_PATH = "./src/test/resources/testdata1.xlsx";
		File file=new File(EXCEL_FILE_PATH);
		FileInputStream fis = new FileInputStream(file);
		XSSFWorkbook workbook = new XSSFWorkbook(fis);
		System.out.println("Test data file opened");
		
		//get rows and columns in sheet
		XSSFSheet sheet =workbook.getSheet("Sheet1");
		int rowcount=sheet.getLastRowNum()+1;
		int colcount=sheet.getRow(0).getLastCellNum();
		
		for (int i = 1; i < rowcount; i++) {
			for (int j = 0; j < colcount; j++) {
				XSSFCell cell=sheet.getRow(i).getCell(j);
				String data=cell.getStringCellValue();
				System.out.println("Data "+data);
				
			}
		}
		workbook.close();
	}

}
