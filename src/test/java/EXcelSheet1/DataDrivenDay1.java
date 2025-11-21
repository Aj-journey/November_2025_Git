package EXcelSheet1;

import java.io.FileInputStream;
import java.io.IOException;

import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class DataDrivenDay1 {

	public static void main(String[] args) throws IOException {


	
			FileInputStream fis= new FileInputStream("C:\\Users\\Prime\\OneDrive\\Desktop\\July_DATADriver.xlsx");
			
		
				XSSFWorkbook workbook = new XSSFWorkbook(fis);
				XSSFSheet sheet=workbook.getSheet("July_25");
				
				String s=sheet.getRow(0).getCell(2).getStringCellValue();
				System.out.println(s);
				
				String d=sheet.getRow(1).getCell(1).getStringCellValue();
				System.out.println(d);
				
				
				int a=sheet.getLastRowNum();
				System.out.println(a);
				
				int b=sheet.getRow(0).getLastCellNum();
				System.out.println(b);
				
				
				for(int i=0;i<=a;i++)
				{
					for(int j=0;j<b;j++)
					{
						String as=sheet.getRow(i).getCell(j).getStringCellValue();
						System.out.print(as+" ");
					}
					System.out.println();
				}
				
				
		
				
		
	}

}
