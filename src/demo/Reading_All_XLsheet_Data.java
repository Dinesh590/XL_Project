package demo;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Reading_All_XLsheet_Data {

	public static void main(String[] args) throws IOException {
		FileInputStream fi = new FileInputStream("d:\\data.xlsx");

		Workbook wb = new XSSFWorkbook(fi);
		Sheet ws1 = wb.getSheet("EmpData");

		int rowcount = ws1.getLastRowNum();

		for(int i=1;i<=rowcount;i++) 
		{

			Row row = ws1.getRow(i);
			Cell c1 = row.getCell(0);
			Cell c2 = row.getCell(1);
			Cell c3 = row.getCell(2);
			Cell c4 = row.getCell(3);

			String empid = c1.getStringCellValue();
			String empname = c2.getStringCellValue();
			double sal = c3.getNumericCellValue();
			Boolean status = c4.getBooleanCellValue();

			System.out.println(empid+" "+empname +" "+sal +" "+status);
		}
		wb.close();

	}

}
