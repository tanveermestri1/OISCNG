package OpOI;

import java.io.FileOutputStream;
import java.time.Duration;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.util.List;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.select.Elements;
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;

import io.github.bonigarcia.wdm.WebDriverManager;

public class NiftyOptionChainDownloader {

    public static void main(String[] args) throws Exception {

        WebDriverManager.chromedriver().setup();

        ChromeOptions options = new ChromeOptions();
        options.addArguments("--disable-blink-features=AutomationControlled");
        options.addArguments("--start-maximized");
        options.addArguments("--disable-gpu");

        WebDriver driver = new ChromeDriver(options);

        try {
            driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));

            String url = "https://www.nseindia.com/option-chain";
            driver.get(url);

            // Wait for table to load properly
            Thread.sleep(5000);

            // Capture entire HTML source
            String pageSource = driver.getPageSource();

            // Parse using Jsoup
            Document doc = Jsoup.parse(pageSource);

            // Get all tables
            Elements tables = doc.select("table");

            if (tables.isEmpty()) {
                System.out.println("No tables found!");
                return;
            }

            // Pick largest table (usually the Option Chain)
            org.jsoup.nodes.Element bestTable = tables.get(0);
            for (org.jsoup.nodes.Element t : tables) {
                if (t.text().length() > bestTable.text().length()) {
                    bestTable = t;
                }
            }

            // Create Excel workbook
            XSSFWorkbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("NIFTY Option Chain");

            // ----------- ADD DATE / TIME ROW (TOP OF EXCEL) ---------------
            LocalDateTime now = LocalDateTime.now();
            String runDate = now.format(DateTimeFormatter.ofPattern("dd-MMM-yyyy"));
            String runTime = now.format(DateTimeFormatter.ofPattern("hh:mm:ss a"));

            Row dateRow = sheet.createRow(0);
            dateRow.createCell(0).setCellValue("Run Date");
            dateRow.createCell(1).setCellValue(runDate);
            dateRow.createCell(2).setCellValue("Run Time");
            dateRow.createCell(3).setCellValue(runTime);

            // ----------- WRITE TABLE BELOW DATE / TIME ROW -------------
            List<org.jsoup.nodes.Element> rows = bestTable.select("tr");

            int excelRowIndex = 2; // Start from row 2 (0 = info, 1 = blank or header)

            for (org.jsoup.nodes.Element row : rows) {
                Row excelRow = sheet.createRow(excelRowIndex++);

                List<org.jsoup.nodes.Element> cols = row.select("th, td");

                int colIndex = 0;
                for (org.jsoup.nodes.Element col : cols) {
                    Cell cell = excelRow.createCell(colIndex++);
                    cell.setCellValue(col.text());
                }
            }

            // AUTO-SIZE columns
            for (int i = 0; i < 20; i++) {
                try { sheet.autoSizeColumn(i); } catch (Exception ignore) {}
            }

            // ----------- FILENAME WITH DATE & TIME --------------
            String timestamp = now.format(DateTimeFormatter.ofPattern("yyyy-MM-dd_HH-mm-ss"));
            String fileName = "Nifty_Option_Chain_" + timestamp + ".xlsx";

            // Save Excel
            FileOutputStream fos = new FileOutputStream(fileName);
            workbook.write(fos);
            fos.close();
            workbook.close();

            System.out.println("Excel saved successfully: " + fileName);

        } finally {
            driver.quit();
        }
    }
}