package demo;

import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Demo_Test {

	public static void main(String[] args) throws IOException {
		
		FileInputStream fi = new  FileInputStream("d:\\data.xlsx");
		//"D:\Data.xlsx"
			 Workbook wb = new XSSFWorkbook(fi);	
			 
			 
			 wb.createSheet("Demosheet");
			 
			 FileOutputStream fo = new FileOutputStream("d:\\Dinesh.xlsx");
			 wb.write(fo);
			 wb.close();
			 
		
	}
	
	
	
}
