package excel;

import java.io.FileInputStream;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.Keys;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
// Test data run in same browser
public class DataDriven2 {
	private static final String EXCEL_FILE_PATH = "./src/test/resources/WriteFile.xlsx";
	private static WebDriver driver;

	public static void main(String[] args) {
		// TODO Auto-generated method stub
		String filePath = EXCEL_FILE_PATH;
		driver = new ChromeDriver();
		try {
			FileInputStream fis = new FileInputStream(filePath);
			XSSFWorkbook workbook = new XSSFWorkbook(fis);
			//XSSFSheet sheet = workbook.getSheetAt(2);
			XSSFSheet sheet = workbook.getSheetAt(0);

			int rowcount = sheet.getLastRowNum() - sheet.getFirstRowNum();

			System.out.println(rowcount);
			System.out.println(sheet.getLastRowNum());
			System.out.println(sheet.getFirstRowNum());

			for (int i = 1; i <= rowcount; i++) {
				
				String searchtext = sheet.getRow(i).getCell(0).getStringCellValue();
				if(searchtext==null) {
					break;
				}
				System.out.println("Testdata used is " + searchtext);

				// open website
				driver.get("https://www.asda.co.uk/");
				Thread.sleep(5000);
				String xpath = "/html/body/div[2]/div[3]/div/div[1]/div/div[2]/div/button[1]";
				/*
				 * // accept cookies WebElement acceptcookies =
				 * driver.findElement(By.xpath(xpath)); if (acceptcookies.isDisplayed()) {
				 * acceptcookies.click(); System.out.println("accepted the cookies"); }
				 */
				WebElement searchbox = driver.findElement(By.xpath("//input[@class='search-input']"));
				searchbox.sendKeys(searchtext);
				System.out.println("Search completed: " + searchtext);
			}
			workbook.close();
			fis.close();

		} catch (Exception e) {
			// TODO: handle exception
			e.printStackTrace();
		} finally {
			driver.quit();
		}
	}

}