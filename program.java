import org.jsoup.Jsoup;
import org.jsoup.nodes.Document;
import org.jsoup.nodes.Element;
import org.jsoup.select.Elements;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileOutputStream;

public class WebToExcel {
    public static void main(String[] args) {
        try {
            // 1. Connect to webpage
            String url = "https://example.com";
            Document doc = Jsoup.connect(url).get();

            // 2. Select table rows
            Elements rows = doc.select("table tr");

            // 3. Create Excel workbook
            Workbook workbook = new XSSFWorkbook();
            Sheet sheet = workbook.createSheet("Web Data");

            int rowNum = 0;

            for (Element row : rows) {
                Row excelRow = sheet.createRow(rowNum++);
                Elements cols = row.select("th, td");

                int colNum = 0;
                for (Element col : cols) {
                    Cell cell = excelRow.createCell(colNum++);
                    cell.setCellValue(col.text());
                }
            }

            // 4. Write to file
            FileOutputStream fileOut = new FileOutputStream("output.xlsx");
            workbook.write(fileOut);
            fileOut.close();
            workbook.close();

            System.out.println("Excel file created successfully!");

        } catch (Exception e) {
            e.printStackTrace();
        }
    }
}