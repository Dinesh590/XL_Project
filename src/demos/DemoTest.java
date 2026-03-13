package demos;

import java.io.IOException;

import utils.XLUtils;

public class DemoTest {
public static void main(String[] args) throws IOException {
	
	//int x = XLUtils.getRowCount("d:\\data.xlsx", "EmpData");
	//System.out.println(x);
	
	//int y = XLUtils.getColumnCount("d:\\data.xlsx", "EmpData", 1);
	//System.out.println(y);
	
	//String x = XLUtils.getstringData("d:\\data.xlsx", "EmpData", 1, 0);
	//System.out.println(x);
	
	//double x = XLUtils.getnumericData("d:\\data.xlsx", "EmpData", 1, 2);
	//System.out.println(x);
	
	//boolean x = XLUtils.getbooleanData("d:\\data.xlsx", "EmpData", 1, 3);
	//System.out.println(x);
	
	XLUtils.setcelldata("d:\\data.xlsx", "LoginData", 1, 2, "Pass");
	XLUtils.fillGreencolor("d:\\data.xlsx", "LoginData", 1, 2);
	
	//XLUtils.setcelldata("d:\\data.xlsx", "LoginData", 2, 2, "Fail");
	//XLUtils.fillRedcolor("d:\\data.xlsx", "LoginData", 2, 2);
}


}
