package gitHub_practice;

import java.io.FileInputStream;

import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

public class ExcelUtility {
	public String getDataFromExcelUtility(String sh,int rowno,int cellno) throws Throwable {
		FileInputStream fis= new FileInputStream("./Testdata/testScriptdata.xlsx");
		Workbook wb = WorkbookFactory.create(fis);
		String data = wb.getSheet(sh).getRow(rowno).getCell(cellno).toString();
		System.out.println("update");
		return data;
		
	}

}
