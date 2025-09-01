package com.maven;

import java.awt.Robot;
import java.awt.event.KeyEvent;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.text.SimpleDateFormat;
import java.util.Date;
import java.util.Properties;
import java.util.concurrent.TimeUnit;

import org.apache.commons.io.FileUtils;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.Alert;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.OutputType;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.FluentWait;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.Wait;
import org.openqa.selenium.support.ui.WebDriverWait;

import com.google.common.io.Files;

public class BaseClass {

	public static WebDriver driver;
	public static Actions a;
	public static Robot r;
	public static Alert alert;
	public static JavascriptExecutor js;
	public static Select s;
	public static WebDriverWait wait;

	public static void launchBrowser() {
		driver = new ChromeDriver();
	}

	public static void maximize() {
		driver.manage().deleteAllCookies();
		driver.manage().window().maximize();

	}

	public static void loadUrl(String appUrl) {

		driver.get(appUrl);

	}
	 

	public static void toTitle() {
		String title = driver.getTitle();
		System.out.println(title);

	}

	public static void toCurrenturl() {
		String currentUrl = driver.getCurrentUrl();
		System.out.println(currentUrl);
		

	}

	public static void toPass(WebElement element, String text) {

		element.sendKeys(text);

	}

	public static void toClick(WebElement element) {
		element.click();

	}

	public static void toQuit() {
		driver.quit();

	}

	public static void toDoubleClick(WebElement element) {

		a.doubleClick(element).perform();
	}

	public static void todragAndDrop(WebElement source, WebElement dest) {
		a.dragAndDrop(source, dest);
	}

	public static void takeScreenshot(WebDriver driver, String screenshotName) throws Throwable, IOException {

		TakesScreenshot ts = (TakesScreenshot) driver;

		File src = ts.getScreenshotAs(OutputType.FILE);

		File dest = new File("C:\\Users\\Administrator\\eclipse-workspace\\MavenTest\\src\\test\\java\\photo\\jpg");

		FileUtils.copyFile(src, dest);
	}

	public static void toPressEnter() {
		r.keyPress(KeyEvent.VK_ENTER);
		r.keyPress(KeyEvent.VK_ENTER);

	}

	public static void toTab() {
		r.keyPress(KeyEvent.VK_TAB);
		r.keyRelease(KeyEvent.VK_TAB);

	}

	public static void AlertAccept() {
		Alert alert = driver.switchTo().alert();
		alert.accept();

	}

	public static void toDismissAlert() {
		alert.dismiss();
	}

	public static void toGetTextfromAlert() {
		alert.getText();
	}

	public static void toPassValuestoAlert() {
		// TODO Auto-generated method stub
		alert.sendKeys("values");
	}

	public static void toScrollDown(WebElement element) {
		JavascriptExecutor js = (JavascriptExecutor) driver;
		js.executeScript("arguments[0].ScrollIntoView(true)", element);

	}

	public static void toScrollUp(WebElement element) {
		js.executeScript("arguments[0].ScrollIntoView(false)", element);
	}

	public static void toOuterFrame() {
		driver.switchTo().parentFrame();
	}

	public static void toMainFrames() {
		driver.switchTo().defaultContent();
	}

	public static void toGetWindowId() {
		driver.getWindowHandle();
	}

	public static void toGetMultipleWindowsId() {
		driver.getWindowHandles();
	}

	public static void toSelectByValue(WebElement element) {
		Select s = new Select(element);
		s.selectByValue("value");

	}

	public static void toFindMultipleSelect() {
		s.isMultiple();
		
	}

	public static void toGetAllSelectedOptions(WebElement element) {
		s.getAllSelectedOptions();

	}

	public static void toGetOptions() {
		s.getOptions();
	}

	public static void toSelectByIndex(int index) {
		s.selectByIndex(index);
	}

	public static  String excelRead(int rowNo, int cellNo) throws IOException {

		File f = new File(
				"C:\\Users\\Administrator\\eclipse-workspace\\MavenTest\\Worksheets\\New Microsoft Excel Worksheet.xlsx");

		// to read a file

		FileInputStream fis = new FileInputStream(f);

		XSSFWorkbook book = new XSSFWorkbook(fis);

		Sheet sh = book.getSheet("sheet1");

		Row r = sh.getRow(rowNo);

		Cell c = r.getCell(cellNo);

		int cellType = c.getCellType();

		String value = "";
		if (cellType == 1) {
			value = c.getStringCellValue();
			System.out.println(value);

		}

		else if (DateUtil.isCellDateFormatted(c)) {
			Date dd = c.getDateCellValue();

			SimpleDateFormat date = new SimpleDateFormat("dd/MM/yyyy");
			value = date.format(dd);
			System.out.println(value);

		} else {
			double numericCellValue = c.getNumericCellValue();

			long l = (long) numericCellValue;

			value = String.valueOf(l);
			System.out.println(value);

		}
		return value;
	}

	public  String getPropertyKeyValue(String key) throws Throwable {

		FileInputStream fis = new FileInputStream(
				"C:\\\\Users\\\\Administrator\\\\eclipse-workspace\\\\MavenTest\\\\Worksheets\\\\New Microsoft Excel Worksheet.xlsx");

		Properties pobj = new Properties();

		pobj.load(fis);

		return pobj.getProperty(key);
	}
	
}
