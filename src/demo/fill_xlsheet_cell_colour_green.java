package demo;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class fill_xlsheet_cell_colour_green {

	public static void main(String[] args) throws IOException {
		FileInputStream fi = new FileInputStream("d:\\data.xlsx");

		Workbook wb = new XSSFWorkbook(fi);
		Sheet ws1 = wb.getSheet("LoginData");
		Row row = ws1.getRow(1);
		Cell cell = row.createCell(2);
		
		cell.setCellValue("Pass");
		
		CellStyle pstyle = wb.createCellStyle();
		pstyle.setFillForegroundColor(IndexedColors.BRIGHT_GREEN.getIndex());
		pstyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
		
		cell.setCellStyle(pstyle);
		
		cell.setCellValue("Pass");
		
		FileOutputStream fo = new FileOutputStream("d:\\result.xlsx");
		wb.write(fo);
		wb.close();

	}

}
