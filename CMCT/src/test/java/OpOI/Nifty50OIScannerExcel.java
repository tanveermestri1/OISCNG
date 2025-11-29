package OpOI;

import java.io.FileOutputStream;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.time.Duration;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.net.http.HttpTimeoutException;
import java.util.Optional;
import java.util.TreeMap;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;

public class Nifty50OIScannerExcel 
{

    private static final String[] NIFTY50 = {
        "RELIANCE","TCS","INFY","HDFCBANK","ICICIBANK","LT","SBIN","KOTAKBANK",
        "BHARTIARTL","HINDUNILVR","BAJAJFINSV","BAJFINANCE","AXISBANK","ITC",
        "M&M","MARUTI","HCLTECH","ULTRACEMCO","TITAN","WIPRO","POWERGRID","NTPC",
        "ADANIENT","ASIANPAINT","SUNPHARMA","TECHM","TATAMOTORS","TATASTEEL",
        "COALINDIA","CIPLA","DIVISLAB","DRREDDY","GRASIM","HEROMOTOCO","JSWSTEEL",
        "NESTLEIND","ONGC","SBILIFE","SHREECEM","TATACONSUM","UPL","BRITANNIA",
        "EICHERMOT","APOLLOHOSP","BPCL","HDFCLIFE","ADANIPORTS"
    };

    private static final String URL_TEMPLATE = "https://www.nseindia.com/api/option-chain-equities?symbol=%s";
    private static final int MAX_RETRIES = 3;

    private final HttpClient client = HttpClient.newBuilder()
            .connectTimeout(Duration.ofSeconds(5))
            .build();

    private final ObjectMapper mapper = new ObjectMapper();

    // Excel workbook fields
    private Workbook workbook;
    private Sheet sheet;
    private int excelRow;

    public static void main(String[] args) {
        new Nifty50OIScannerExcel().start();
    }

    public void start() {
        System.out.println("Starting Nifty50 OI Scanner...");

        // Prepare date/time for filename and sheet
        LocalDateTime now = LocalDateTime.now();
        String fileTimestamp = now.format(DateTimeFormatter.ofPattern("yyyy-MM-dd_HH-mm-ss"));
        String runDate = now.format(DateTimeFormatter.ofPattern("dd-MMM-yyyy"));
        String runTime = now.format(DateTimeFormatter.ofPattern("hh:mm:ss a"));

        // Initialize workbook and sheet
        workbook = new XSSFWorkbook();
        sheet = workbook.createSheet("OI Results");
        // Row pointer; row 0 = run-info; row 1 = header; data starts at row 2
        excelRow = 2;

        // Create run info and header
        createRunInfoRow(runDate, runTime);
        createExcelHeader();

        // Process each symbol
        for (String symbol : NIFTY50) {
            try {
                // small pause to avoid hammering endpoint; you can adjust
                Thread.sleep(400);

                Optional<JsonNode> rootOpt = fetchJson(symbol);
                if (rootOpt.isEmpty()) {
                    writeRow(symbol, "N/A", "N/A", "N/A", 0d, 0d, "Fetch Failed");
                    continue;
                }
                processSymbol(symbol, rootOpt.get());
            } catch (InterruptedException ie) {
                Thread.currentThread().interrupt();
                System.out.println("Interrupted while sleeping between requests.");
            } catch (Exception ex) {
                System.out.println("Error processing " + symbol + ": " + ex.getMessage());
                ex.printStackTrace();
                writeRow(symbol, "N/A", "N/A", "N/A", 0d, 0d, "Error");
            }
        }

        // Autosize columns for readability
        autosizeColumns(7);

        // Save workbook with timestamp in filename
        String filename = "Nifty50_OI_Report_" + fileTimestamp + ".xlsx";
        saveExcel(filename);

        System.out.println("Completed. Excel saved as: " + filename);
    }

    private Optional<JsonNode> fetchJson(String symbol) {
        String url = String.format(URL_TEMPLATE, symbol);

        for (int attempt = 1; attempt <= MAX_RETRIES; attempt++) {
            try {
                HttpRequest req = HttpRequest.newBuilder()
                        .uri(URI.create(url))
                        .timeout(Duration.ofSeconds(10))
                        // Headers help mimic a normal browser request; adjust if NSE blocks
                        .header("User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64)")
                        .header("Accept", "*/*")
                        .header("Referer", "https://www.nseindia.com/")
                        .GET()
                        .build();

                HttpResponse<String> resp = client.send(req, HttpResponse.BodyHandlers.ofString());

                if (resp.statusCode() == 200) {
                    return Optional.of(mapper.readTree(resp.body()));
                } else {
                    System.out.println(symbol + ": HTTP " + resp.statusCode() + " (attempt " + attempt + ")");
                }
            } catch (HttpTimeoutException hte) {
                System.out.println(symbol + ": Timeout (attempt " + attempt + ")");
            } catch (Exception ex) {
                System.out.println(symbol + ": " + ex.getMessage() + " (attempt " + attempt + ")");
            }

            // backoff between retries
            try {
                Thread.sleep(500);
            } catch (InterruptedException ie) {
                Thread.currentThread().interrupt();
                break;
            }
        }

        return Optional.empty();
    }

    private void processSymbol(String symbol, JsonNode root) {
        JsonNode records = root.path("records");
        if (!records.isObject()) {
            writeRow(symbol, "N/A", "N/A", "N/A", 0d, 0d, "No records");
            return;
        }

        double underlying = records.path("underlyingValue").asDouble(0d);
        JsonNode data = records.path("data");
        if (!data.isArray() || data.size() == 0) {
            writeRow(symbol, "N/A", "N/A", "N/A", 0d, 0d, "No data");
            return;
        }

        TreeMap<Double, JsonNode> strikes = new TreeMap<>();
        for (JsonNode node : data) {
            double sp = node.path("strikePrice").asDouble(-1d);
            if (sp > 0) strikes.put(sp, node);
        }

        if (strikes.isEmpty()) {
            writeRow(symbol, "N/A", "N/A", "N/A", 0d, 0d, "No strikes");
            return;
        }

        // Determine ATM strike
        Double floor = strikes.floorKey(underlying);
        Double ceil = strikes.ceilingKey(underlying);
        double atm;
        if (floor == null && ceil != null) atm = ceil;
        else if (ceil == null && floor != null) atm = floor;
        else if (floor == null) {
            writeRow(symbol, "N/A", "N/A", "N/A", 0d, 0d, "ATM missing");
            return;
        } else {
            atm = (Math.abs(floor - underlying) <= Math.abs(ceil - underlying)) ? floor : ceil;
        }

        Double atmM1 = strikes.lowerKey(atm);
        Double atmP1 = strikes.higherKey(atm);

        if (atmM1 == null || atmP1 == null) {
            // still write something useful
            writeRow(symbol, formatStrike(atmM1), formatStrike(atm), formatStrike(atmP1), 0d, 0d, "ATM neighbors missing");
            return;
        }

        double totalCE = sumOI(strikes.get(atmM1), "CE")
                       + sumOI(strikes.get(atm), "CE")
                       + sumOI(strikes.get(atmP1), "CE");

        double totalPE = sumOI(strikes.get(atmM1), "PE")
                       + sumOI(strikes.get(atm), "PE")
                       + sumOI(strikes.get(atmP1), "PE");

        String result = (totalCE < 0 && totalPE > 0) ? "MATCH" : "NO MATCH";

        writeRow(symbol, formatStrike(atmM1), formatStrike(atm), formatStrike(atmP1), totalCE, totalPE, result);
    }

    private double sumOI(JsonNode optionNode, String type) {
        if (optionNode == null || optionNode.isMissingNode()) return 0d;
        JsonNode side = optionNode.path(type);
        if (!side.isObject()) return 0d;
        JsonNode oi = side.path("changeinOpenInterest");
        return oi.isNumber() ? oi.asDouble(0d) : 0d;
    }

    private void createRunInfoRow(String runDate, String runTime) {
        // Row 0 = run info
        Row runRow = sheet.createRow(0);
        Cell c0 = runRow.createCell(0);
        c0.setCellValue("Run Date");
        Cell c1 = runRow.createCell(1);
        c1.setCellValue(runDate);
        Cell c2 = runRow.createCell(2);
        c2.setCellValue("Run Time");
        Cell c3 = runRow.createCell(3);
        c3.setCellValue(runTime);
    }

    private void createExcelHeader() {
        Row row = sheet.createRow(1);
        String[] titles = {"Symbol", "ATM-1", "ATM", "ATM+1", "CE Total OI", "PE Total OI", "Result"};
        for (int i = 0; i < titles.length; i++) {
            Cell cell = row.createCell(i);
            cell.setCellValue(titles[i]);
        }
    }

    private void writeRow(String sym, String a1, String atm, String a2, double ce, double pe, String res) {
        Row row = sheet.createRow(excelRow++);
        row.createCell(0).setCellValue(sym);
        row.createCell(1).setCellValue(a1);
        row.createCell(2).setCellValue(atm);
        row.createCell(3).setCellValue(a2);
        row.createCell(4).setCellValue(ce);
        row.createCell(5).setCellValue(pe);
        row.createCell(6).setCellValue(res);
    }

    private void autosizeColumns(int count) {
        for (int i = 0; i < count; i++) {
            try {
                sheet.autoSizeColumn(i);
            } catch (Exception e) {
                // ignore autosize errors for extremely long text
            }
        }
    }

    private void saveExcel(String filename) {
        try (FileOutputStream out = new FileOutputStream(filename)) {
            workbook.write(out);
            workbook.close();
        } catch (Exception e) {
            System.out.println("Failed saving excel: " + e.getMessage());
            e.printStackTrace();
        }
    }

    private String formatStrike(Double d) {
        return d == null ? "-" : String.format("%.0f", d);
    }
}