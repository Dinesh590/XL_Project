
package demo;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Count_no_of_columns_xlsheet {

	public static void main(String[] args) throws IOException {
		
		FileInputStream fi = new FileInputStream("d:\\data.xlsx");

		Workbook wb = new XSSFWorkbook(fi);
		Sheet ws1 = wb.getSheet("Sheet1");
		

		Row row1= ws1.getRow(0);
		Row row2 = ws1.getRow(1);
		
		short row1_colcount = row1.getLastCellNum();
		short row2_colcount = row2.getLastCellNum();
		

		System.out.println(row1_colcount);
		System.out.println(row2_colcount);

		wb.close();

	}

}
