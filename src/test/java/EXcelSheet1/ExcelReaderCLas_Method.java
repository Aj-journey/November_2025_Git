package EXcelSheet1;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class ExcelReaderCLas_Method {

	public static String [][] excelReader(String Path,String sheetname) throws IOException
	{
		FileInputStream fis = new FileInputStream(Path);
		
		XSSFWorkbook workbook= new XSSFWorkbook(fis);
		
		XSSFSheet sheet=workbook.getSheet(sheetname);
		
		int r=sheet.getLastRowNum()+1;
		int c=sheet.getRow(0).getLastCellNum();
		
		String [][] st= new String [r][c];
		
		for(int i=0;i<r;i++)
		{
			for(int j=0;j<c;j++)
			{
				st [i][j]=sheet.getRow(i).getCell(j).getStringCellValue();
				
			}
			
		}
		return st;
	}
	public static void main (String [] args) throws IOException
	{
		String [][] str=ExcelReaderCLas_Method.excelReader("C:\\Users\\Prime\\OneDrive\\Desktop\\July_DATADriver.xlsx", "July_25");
		
		for(String s[]:str)
		{
			for(String value:s)
			{
				System.out.print(value+" ");
			}
			System.out.println();
			
		}
		
	}
	
	
}
