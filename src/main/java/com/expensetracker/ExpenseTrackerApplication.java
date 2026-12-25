package com.expensetracker;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDate;
import java.time.YearMonth;
import java.time.format.TextStyle;
import java.util.Locale;

public class ExpenseTrackerApplication {

    public static void main(String[] args) {

        try {
            generateExpenseWorkbook();
            System.out.println("Excel workbook generated successfully!");
        }

        catch (IOException e) {
            System.out.println("Error generating workbook: " + e.getMessage());
        }
    }

    public static void generateExpenseWorkbook() throws IOException {

        Path outputDirectory = Path.of(System.getProperty("user.home"),
                "Downloads");
        Files.createDirectories(outputDirectory);

        Path filePath = outputDirectory.resolve("Expense_Tracker_July_to_December_2026.xlsx");

        try (Workbook workbook = new XSSFWorkbook()) {

            // Create header styles
            CellStyle titleStyle = createTitleStyle(workbook);
            CellStyle headerStyle = createHeaderStyle(workbook);
            CellStyle dateStyle = createDateStyle(workbook);

            // Generate six monthly sheets
            YearMonth startMonth = YearMonth.of(2026, 7);

            for (int i = 0; i < 6; i++) {

                YearMonth currentMonth = startMonth.plusMonths(i);

                String sheetName = currentMonth.getMonth()
                        .getDisplayName(TextStyle.SHORT, Locale.ENGLISH);

                Sheet sheet = workbook.createSheet(sheetName);

                createMonthlySheet(sheet, currentMonth, titleStyle, headerStyle, dateStyle);

            }

            // Save workbook
            try (OutputStream outputStream = Files.newOutputStream(filePath)) {
                workbook.write(outputStream);
            }
        }

        System.out.println("File saved at: " + filePath.toAbsolutePath());
    }


    private static void createMonthlySheet(
            Sheet sheet,
            YearMonth month,
            CellStyle titleStyle,
            CellStyle headerStyle,
            CellStyle dateStyle) {

        String[] headers = {
                "Date", "Rent", "Wifi", "Parlour", "Transport",
                "Badminton", "Petrol", "Medicines", "Gas", "Milk",
                "Eggs", "Fruits", "Grocery", "Reliance", "LightBill",
                "Chicken", "Mom", "Dad", "Mihir", "Friends",
                "Relatives", "Paneer", "Junk Food", "Outing", "Flat Saman", "Others"
        };

        int lastColumnIndex = headers.length - 1;

        // First header row
        Row titleRow = sheet.createRow(0);

        Cell datesTitle = titleRow.createCell(0);
        datesTitle.setCellValue("Dates and Description");
        datesTitle.setCellStyle(titleStyle);

        Cell categoriesTitle = titleRow.createCell(1);
        categoriesTitle.setCellValue("Categories");
        categoriesTitle.setCellStyle(titleStyle);

        // Merge Categories across all category columns
        sheet.addMergedRegion(
                new CellRangeAddress(0, 0, 1, lastColumnIndex)
        );

        // Second header row
        Row headerRow = sheet.createRow(1);

        for (int i = 0; i < headers.length; i++) {
            Cell cell = headerRow.createCell(i);
            cell.setCellValue(headers[i]);
            cell.setCellStyle(headerStyle);
        }

        // Generate two rows for every date
        int totalDays = month.lengthOfMonth();

        for (int day = 1; day <= totalDays; day++) {

            LocalDate date = month.atDay(day);

            int descriptionRowIndex = 2 + (day - 1) * 2;
            int amountRowIndex = descriptionRowIndex + 1;

            Row descriptionRow = sheet.createRow(descriptionRowIndex);
            Row amountRow = sheet.createRow(amountRowIndex);

            // Date cell
            Cell dateCell = descriptionRow.createCell(0);
            dateCell.setCellValue(java.sql.Date.valueOf(date));
            dateCell.setCellStyle(dateStyle);

            // Merge date cell across description and amount rows
            sheet.addMergedRegion(
                    new CellRangeAddress(
                            descriptionRowIndex,
                            amountRowIndex,
                            0,
                            0
                    )
            );
        }

        // Set column widths
        sheet.setColumnWidth(0, 23 * 256);

        for (int i = 1; i <= lastColumnIndex; i++) {
            sheet.setColumnWidth(i, 18 * 256);
        }

        // Keep headers visible while scrolling
        sheet.createFreezePane(1, 2);
    }


    private static CellStyle createTitleStyle(Workbook workbook) {

        CellStyle style = workbook.createCellStyle();

        Font font = workbook.createFont();
        font.setBold(true);
        font.setFontHeightInPoints((short) 12);

        style.setFont(font);
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        return style;
    }

    private static CellStyle createHeaderStyle(Workbook workbook) {

        CellStyle style = workbook.createCellStyle();

        Font font = workbook.createFont();
        font.setBold(true);

        style.setFont(font);
        style.setAlignment(HorizontalAlignment.CENTER);

        style.setFillForegroundColor(
                IndexedColors.LIGHT_BLUE.getIndex()
        );

        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        return style;
    }

    private static CellStyle createDateStyle(Workbook workbook) {

        CellStyle style = workbook.createCellStyle();

        CreationHelper helper = workbook.getCreationHelper();

        style.setDataFormat(
                helper.createDataFormat().getFormat(
                        "d mmm yyyy, ddd"
                )
        );

        style.setAlignment(HorizontalAlignment.CENTER);
        style.setVerticalAlignment(VerticalAlignment.CENTER);

        return style;
    }
}
