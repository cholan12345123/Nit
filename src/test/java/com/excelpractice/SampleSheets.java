package com.excelpractice;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.text.SimpleDateFormat;
import java.util.Date;
import java.util.Iterator;
import java.util.function.Consumer;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Comment;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Header;
import org.apache.poi.ss.usermodel.RichTextString;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.util.SystemOutLogger;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class SampleSheets {

	public static void main(String[] args) throws IOException {
		// file object creation

		File f = new File(
				"C:\\Users\\Administrator\\eclipse-workspace\\MavenTest\\Worksheets\\New Microsoft Excel Worksheet.xlsx");

		// to read a file

		FileInputStream fis = new FileInputStream(f);

		XSSFWorkbook book = new XSSFWorkbook(fis);

		Sheet sh = book.getSheet("Sheet1");

		for (int i = 0; i < sh.getPhysicalNumberOfRows(); i++) {

			Row r1 = sh.getRow(i);

			for (int j = 0; j <r1.getPhysicalNumberOfCells(); j++) {
				Cell c1 = r1.getCell(j);
				
				
				int cellType = c1.getCellType();
				if (cellType==1) {
					String value = c1.getStringCellValue();
					System.out.println(value);
					
				}
				
				else if (DateUtil.isCellDateFormatted(c1)) {
					Date dd = c1.getDateCellValue();
					
					SimpleDateFormat date=new SimpleDateFormat("dd-MMM/yyyy");
					String value = date.format(dd);
					System.out.println(value);
					
				}
				else {
					double numericCellValue = c1.getNumericCellValue();
					
					long l=(long)numericCellValue;
					
					
					String value = String.valueOf(l);
					System.out.println(value);

				}
			}

		}

	}

}
