package excel;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.time.Duration;

import org.apache.poi.xssf.usermodel.*;
import org.openqa.selenium.By;
import org.openqa.selenium.Keys;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;

public class AccessDataFromExcelFile {

	static WebDriver driver;
	static String username ;
	static String password = null;

	public static void main(String[] args) throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		driverSetUp();
		browserSetUp();

		userLogin();

	}

	private static void driverSetUp() {
		// TODO Auto-generated method stub
		driver = new ChromeDriver();
		driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
		driver.manage().window().maximize();

	}

	private static void browserSetUp() {
		// TODO Auto-generated method stub
		driver.get("https://www.asda.co.uk/");
		String xpath = "/html/body/div[2]/div[3]/div/div[1]/div/div[2]/div/button[1]";
		// accept cookies
		WebElement acceptcookies = driver.findElement(By.xpath(xpath));
		acceptcookies.click();
		System.out.println("accepted the cookies");
	}

	private static void userLogin() throws IOException, InterruptedException {
		// TODO Auto-generated method stub
		WebElement signinbtn = driver
				.findElement(By.cssSelector("#root > div > header > div > div.top-nav > ul > li.sign-in_btn > a"));
		signinbtn.click();

		Thread.sleep(1000);

		WebElement usernamefield = driver.findElement(By.xpath("//input[@aria-label='Email or phone number']"));
		readInputFromExcel();
		usernamefield.sendKeys(username);
		
		System.out.println(username);
		System.out.println(password);
		
		System.out.println("entered username");
		/*
		 * Thread.sleep(1000); WebElement
		 * passwordfield=driver.findElement(By.xpath("//input[@id='password']"));
		 * passwordfield.sendKeys(password); System.out.println("entering password");
		 */
	}

	private static void readInputFromExcel() throws IOException {
		// TODO Auto-generated method stub
		File testdata1 = new File("./src/test/resources/testdata1.xlsx");

		FileInputStream inputStream = new FileInputStream(testdata1);
		@SuppressWarnings("resource")
		XSSFWorkbook wb = new XSSFWorkbook(inputStream);
		XSSFSheet sheet = wb.getSheet("Sheet1");
		XSSFRow row1 = sheet.getRow(1);
		XSSFCell cell = row1.getCell(0);

		String username = cell.getStringCellValue();
		System.out.println("The value from excel: " + username);

		XSSFSheet sheetbk = wb.getSheet("Sheet2");
		XSSFRow row2 = sheetbk.getRow(1);
		XSSFCell cell1 = row2.getCell(0);

		String password = cell1.getStringCellValue();
		System.out.println("The value from excel: " + password);

	}

}
