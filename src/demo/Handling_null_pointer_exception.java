package demo;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Handling_null_pointer_exception {

	public static void main(String[] args) throws IOException {
		// script to handle "null pointer exception" that occurs while reading when no data found
		FileInputStream fi = new FileInputStream("d:\\data.xlsx");

		Workbook wb = new XSSFWorkbook(fi);
		Sheet ws1 = wb.getSheet("EmpData");
		Row row = ws1.getRow(1);
		
		Cell cell= row.getCell(4);
		
		try {
			String data = cell.getStringCellValue();
			System.out.println(data);
			
		} catch (Exception e) {
			System.out.println("no data found");
		}

	}

}
