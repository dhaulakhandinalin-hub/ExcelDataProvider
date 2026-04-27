package dataDriven.excelDataProvider;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.testng.annotations.DataProvider;
import org.testng.annotations.Test;

public class dataProvide {
	
	@Test(dataProvider= "driveTest")
	public void testCaseData(String greeting,String communication,String id)
	{
		System.out.println(greeting+" "+communication+" "+id);
	}
	
	@DataProvider(name="driveTest")
	public Object[][] getData() throws IOException
	{
		//Object[][] data = {{"hello","text","1"},{"bye","call","2"},{"solo","message","3"}};
		FileInputStream file =new FileInputStream(System.getProperty("user.dir")+"\\DataResources\\dataExcel.xlsx");
		XSSFWorkbook wb = new XSSFWorkbook(file);
		XSSFSheet sheet=wb.getSheetAt(0);
		int rowCount=sheet.getPhysicalNumberOfRows();
		XSSFRow row=sheet.getRow(0);
		int colCount=row.getLastCellNum();
		Object[][] data = new Object[rowCount-1][colCount];
		for(int i=0;i<rowCount-1;i++)
		{
			row=sheet.getRow(i+1);//i+1 to skip the header row
			for(int j=0;j<colCount;j++)
			{
				data[i][j]=row.getCell(j).toString();
			}
		}
		return data;
	}

}
