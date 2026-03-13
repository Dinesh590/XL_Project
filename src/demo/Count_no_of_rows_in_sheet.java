package demo;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Count_no_of_rows_in_sheet {

	public static void main(String[] args) throws IOException {

		FileInputStream fi = new FileInputStream("d:\\data.xlsx");

		Workbook wb = new XSSFWorkbook(fi);
		Sheet ws1 = wb.getSheet("Sheet1");
		Sheet ws2 = wb.getSheet("Sheet2");

		int sheet1_rowcount = ws1.getLastRowNum();
		int sheet2_rowcount = ws2.getLastRowNum();

		System.out.println(sheet1_rowcount);
		System.out.println(sheet2_rowcount);

		wb.close();
	}

}
