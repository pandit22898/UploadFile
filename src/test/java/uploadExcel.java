import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.time.Duration;
import java.util.Iterator;
import java.util.List;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;
import org.testng.Assert;

public class uploadExcel {

	public static void main(String[] args) throws IOException, InterruptedException {
		
		System.setProperty("webdriver.chrome.driver", "C:\\Build Tool\\chromedriver-win64\\chromedriver-win64\\chromedriver.exe");
		WebDriver driver = new ChromeDriver();
		driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(7));
		driver.manage().window().maximize();
		
		String fruit = "Papaya";
		String ActualPrice;
		String UpdatedPrice = "400";
		String filePath = "C:\\Users\\Styloboy\\Downloads\\download.xlsx";
		
		//download
		driver.get("https://rahulshettyacademy.com/upload-download-test/index.html");
		driver.findElement(By.id("downloadButton")).click();
		Thread.sleep(1000);
		
		//edit
		int row = getRowIndex(filePath,fruit);
		int col = getColIndex(filePath);
		updateCell(filePath, row, col, UpdatedPrice);
		
		
		
		//upload
		WebElement uploadBtn = driver.findElement(By.id("fileinput"));
		uploadBtn.sendKeys("C:\\Users\\Styloboy\\Downloads\\download.xlsx");
		
		
		//verify
		WebElement toast = driver.findElement(By.cssSelector(".Toastify__toast-body div:nth-child(2)"));
		
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));
		wait.until(ExpectedConditions.visibilityOf(toast));
		String toastMessage = toast.getText();
		Assert.assertEquals(toastMessage, "Updated Excel Data Successfully.");
		
		wait.until(ExpectedConditions.invisibilityOf(toast));
		
		String priceCol = driver.findElement(By.xpath("//div[text()='Price']")).getAttribute("data-column-id");
		String actualPrice = driver.findElement(By.xpath("//div[text()='"+fruit+"']/parent::div/parent::div/div[@id='cell-"+priceCol+"-undefined']/div")).getText();
		
		Assert.assertEquals(actualPrice, UpdatedPrice);
		driver.close();
		

	}

	private static void updateCell(String filePath, int row, int col, String updatedPrice) throws IOException {
		
		FileInputStream fis = new FileInputStream(filePath);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet = wb.getSheet("Sheet1");
		XSSFRow rowField = sheet.getRow(row);
		XSSFCell cellField = rowField.getCell(col);
		
		cellField.setCellValue(updatedPrice);
		
		FileOutputStream fos = new FileOutputStream(filePath);
		wb.write(fos);
		wb.close();
		fos.close();
		
		
	}

	private static int getRowIndex(String filePath, String fruit) throws IOException {
		
		FileInputStream fis = new FileInputStream(filePath);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet = wb.getSheet("Sheet1");
		
		Iterator<Row> rows = sheet.iterator();
		
		int k = 0;
		int rowIndex = 0;
		
		while(rows.hasNext()) {
			Row row = rows.next();
			Iterator<Cell> cells = row.cellIterator();
			
			while(cells.hasNext()) {
				
				Cell cellValue = cells.next();
					if(cellValue.getCellType()==CellType.STRING && cellValue.getStringCellValue().equalsIgnoreCase(fruit)) {
						
						rowIndex=k;
						
					}
				
				
			}
			
			k++;
		}
		
		return rowIndex;
		
	}
	

	private static int getColIndex(String filePath) throws IOException {
		
		FileInputStream fis = new FileInputStream(filePath);
		XSSFWorkbook wb = new XSSFWorkbook(fis);
		XSSFSheet sheet = wb.getSheet("Sheet1");
		
		Iterator<Row> rows = sheet.iterator();
		Row firstRow = rows.next();
		Iterator<Cell> firstRowCells = firstRow.cellIterator();
		int k = 0;
		int colIndex = 0;
		while(firstRowCells.hasNext()) {
			Cell ce = firstRowCells.next();
				if(ce.getStringCellValue().equalsIgnoreCase("Price")) {
					
					colIndex=k;
					
				}
				k++;
				
		}
		
		return colIndex;
		
	}

}
