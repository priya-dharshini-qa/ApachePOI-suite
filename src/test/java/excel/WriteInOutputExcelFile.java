package excel;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.devtools.v117.browser.Browser;

public class WriteInOutputExcelFile {
	private static final String EXCEL_FILE_PATH = "./src/test/resources/WriteFile.xlsx";
	private static final String SHEET_NAME = "Search";
	private static WebDriver driver;

	public static void main(String[] args) throws InterruptedException, FileNotFoundException, IOException {
		InitialiseSetUp();
		searchTest();
	}

	private static void InitialiseSetUp() throws InterruptedException {
		// TODO Auto-generated method stub
		// open website
		driver = new ChromeDriver();
		driver.get("https://www.asda.co.uk/");
		Thread.sleep(5000);
		String xpath = "/html/body/div[2]/div[3]/div/div[1]/div/div[2]/div/button[1]";
		// accept cookies
		WebElement acceptcookies = driver.findElement(By.xpath(xpath));
		acceptcookies.click();
		System.out.println("accepted the cookies");
	}

	private static void searchTest() throws InterruptedException, FileNotFoundException, IOException {
		// TODO Auto-generated method stub
		File file = new File(EXCEL_FILE_PATH);
		try (FileInputStream fis = new FileInputStream(file);) {
			XSSFWorkbook workbook = new XSSFWorkbook(fis);
			XSSFSheet sheet = workbook.getSheet("Search");
			int rowcount = sheet.getLastRowNum() - sheet.getFirstRowNum();
			for (int i = 1; i <= rowcount; i++) {
				Row row = sheet.getRow(i);

				String searchtext = sheet.getRow(i).getCell(0).getStringCellValue();
				System.out.println(searchtext);
				Search(searchtext);

				String pageSource = driver.getPageSource();
				XSSFCell cell = (XSSFCell) row.createCell(1);

				if (pageSource.contains(searchtext)) {
					cell.setCellValue("Search PASSED");
				} else {
					setCellValue(cell, "FAIL");
					closeBrowser();
				}
				Thread.sleep(3000);
			}
			try (FileOutputStream fos = new FileOutputStream(file);) {
				workbook.write(fos);
			}
			workbook.close();
		}
	}

	private static void setCellValue(XSSFCell cell, String value) {
		// TODO Auto-generated method stub
		cell.setCellValue(value);
	}

	private static void closeBrowser() {
		// TODO Auto-generated method stub
		Browser.close();
		System.out.println("Browser closed");
	}

	private static void Search(String searchtext) {
		// TODO Auto-generated method stub
		WebElement searchbox = driver.findElement(By.xpath("//input[@class='search-input']"));
		searchbox.sendKeys(searchtext);
		System.out.println("Search completed: " + searchtext);
		searchbox.clear();
	}

}
