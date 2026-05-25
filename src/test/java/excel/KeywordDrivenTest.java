package excel;

import java.io.FileInputStream;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;

public class KeywordDrivenTest {
	private static final String EXCEL_FILE_PATH = "./src/test/resources/testdata1.xlsx";
	private static WebDriver driver;

	public static void main(String[] args) {
		// TODO Auto-generated method stub
		String filePath = EXCEL_FILE_PATH;
		driver = new ChromeDriver();
		try {
			FileInputStream fis = new FileInputStream(filePath);
			XSSFWorkbook workbook = new XSSFWorkbook(fis);
			XSSFSheet sheet = workbook.getSheet("Keyword");

			int rowcount = sheet.getLastRowNum() - sheet.getFirstRowNum();

			for (int i = 1; i <= rowcount; i++) {
				String Keyword = sheet.getRow(i).getCell(1).getStringCellValue();
				XSSFCell testDataCell = sheet.getRow(i).getCell(2);

				String testdata = "";
				if (testDataCell != null) {
					if (testDataCell.getCellType() == testDataCell.CELL_TYPE_STRING) {
						testdata = testDataCell.getStringCellValue();
					} else if (testDataCell.getCellType() == testDataCell.CELL_TYPE_NUMERIC) {
						testdata = String.valueOf((int) testDataCell.getNumericCellValue());
					}
				}
				if (testdata.isEmpty()) {
					System.out.println("Test data is empty for the test step " + i);
					continue;
				}
				switch (Keyword.toLowerCase()) {
				case "open website":
					openWebsite(testdata);
					break;
				case "search":
					search(testdata);
					break;
				case "verify Title":
					verifyTitle();
					break;
				case "close browser":
					closeBrowser(testdata);
					break;
				default:
					System.out.println("Keyword not present in test data sheet: " + Keyword);
					break;
				}
			}
			workbook.close();
			fis.close();
		} catch (Exception e) {
			// TODO: handle exception
			e.printStackTrace();
		}
		
	}

	private static void openWebsite(String testdata) throws InterruptedException {
		// TODO Auto-generated method stub
		driver.get(testdata);
		sleep(1000);
		System.out.println("Opened website");
	}

	private static void sleep(long milliseconds) {
		// TODO Auto-generated method stub
		try {
			Thread.sleep(milliseconds);
		} catch (Exception e) {
			// TODO: handle exception
			e.printStackTrace();
		}
	}

	private static void verifyTitle() {
		// TODO Auto-generated method stub
		System.out.println("Page Title is " + driver.getTitle());
	}

	private static void search(String testdata) {
		// TODO Auto-generated method stub
		String xpath = "/html/body/div[2]/div[3]/div/div[1]/div/div[2]/div/button[1]";
		// accept cookies
		WebElement acceptcookies = driver.findElement(By.xpath(xpath));
		if (acceptcookies.isDisplayed()) {
			acceptcookies.click();
			System.out.println("accepted the cookies");
		}

		WebElement searchbox = driver.findElement(By.xpath("//input[@class='search-input']"));
		searchbox.sendKeys(testdata);
		System.out.println("Search completed: " + testdata);
	}

	private static void closeBrowser(String testdata) {
		// TODO Auto-generated method stub
		//driver.quit();
		System.out.println("Browser closed");
	}

}
