package org.child;

import java.io.IOException;

import org.openqa.selenium.By;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.support.ui.ExpectedConditions;

import com.maven.BaseClass;

public class ChilGlass extends BaseClass {

	public static void main(String[] args) throws Throwable ,IOException {

		launchBrowser();
		maximize();
		loadUrl("https://www.facebook.com/");
		
		
		WebElement element = driver.findElement(By.xpath("//input[@name='email']"));
		element.sendKeys(excelRead(1, 1));
		
		WebElement element2 = driver.findElement(By.xpath("//input[@type='password']"));
		element2.sendKeys(excelRead(2, 2));
		
	takeScreenshot(driver, "facebook login details");
	}

}
