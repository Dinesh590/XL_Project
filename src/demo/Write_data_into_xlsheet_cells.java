package demo;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Write_data_into_xlsheet_cells {

	public static void main(String[] args) throws IOException {
		
		FileInputStream fi = new FileInputStream("d:\\data.xlsx");

		Workbook wb = new XSSFWorkbook(fi);
		Sheet ws1 = wb.getSheet("LoginData");
		Row row = ws1.getRow(1);
		Cell cell = row.createCell(2);
		
		
		cell.setCellValue("Pass");
		
		FileOutputStream fo = new FileOutputStream("d:\\result.xlsx");
		wb.write(fo);
		wb.close();
	}

}
