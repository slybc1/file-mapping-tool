package com.filemapping.aix;

import java.io.Closeable;
import java.io.IOException;
import java.io.OutputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.Objects;
import org.apache.poi.ss.SpreadsheetVersion;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.Font;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

/** Writes delivery records and per-category counts as a streaming Excel workbook. */
final class ExcelRunLog implements Closeable {
    private static final SpreadsheetVersion XLSX = SpreadsheetVersion.EXCEL2007;
    private static final String DETAIL_NAME = "日志明细";
    private static final String SUMMARY_NAME = "分类汇总";
    private static final int[] DETAIL_WIDTHS = {26, 24, 36, 56, 56, 20, 68};

    private final SXSSFWorkbook workbook;
    private final CellStyle headerStyle;
    private final String[] detailHeaders;
    private final Sheet summarySheet;
    private Sheet detailSheet;
    private int detailSheetNumber = 1;
    private int nextDetailRow = 1;
    private int nextSummaryRow = 1;

    ExcelRunLog(String... detailHeaders) {
        this.detailHeaders = detailHeaders.clone();
        workbook = new SXSSFWorkbook(100);
        try {
            workbook.setCompressTempFiles(true);
            Font headerFont = workbook.createFont();
            headerFont.setBold(true);
            headerStyle = workbook.createCellStyle();
            headerStyle.setFont(headerFont);
            detailSheet = createSheet(DETAIL_NAME, this.detailHeaders, DETAIL_WIDTHS);
            summarySheet = createSheet(SUMMARY_NAME,
                    new String[] {"年份", "业务类型", "成功分类数据行数"}, new int[] {14, 22, 25});
        } catch (RuntimeException failure) {
            try {
                workbook.close();
            } catch (IOException cleanup) {
                failure.addSuppressed(cleanup);
            }
            throw failure;
        }
    }

    void detail(Object... fields) {
        if (fields.length != detailHeaders.length) {
            throw new IllegalArgumentException("Log record does not match the detail headers");
        }
        if (nextDetailRow == XLSX.getMaxRows()) {
            String name = DETAIL_NAME + " " + ++detailSheetNumber;
            detailSheet = createSheet(name, detailHeaders, DETAIL_WIDTHS);
            workbook.setSheetOrder(name, workbook.getSheetIndex(summarySheet));
            nextDetailRow = 1;
        }
        Row row = detailSheet.createRow(nextDetailRow++);
        for (int i = 0; i < fields.length; i++) {
            setText(row, i, Objects.toString(fields[i], ""));
        }
    }

    void summary(String year, String businessType, long successRowCount) {
        Row row = summarySheet.createRow(nextSummaryRow++);
        setText(row, 0, Objects.toString(year, ""));
        setText(row, 1, Objects.toString(businessType, ""));
        row.createCell(2).setCellValue(successRowCount);
    }

    void write(Path destination) throws IOException {
        try (OutputStream stream = Files.newOutputStream(destination)) {
            workbook.write(stream);
        }
    }

    @Override
    public void close() throws IOException {
        workbook.close();
    }

    private Sheet createSheet(String name, String[] headers, int[] widths) {
        Sheet sheet = workbook.createSheet(name);
        sheet.createFreezePane(0, 1);
        Row row = sheet.createRow(0);
        for (int i = 0; i < headers.length; i++) {
            setText(row, i, headers[i]);
            row.getCell(i).setCellStyle(headerStyle);
            sheet.setColumnWidth(i, (i < widths.length ? widths[i] : 24) * 256);
        }
        return sheet;
    }

    private static void setText(Row row, int column, String value) {
        int maxLength = XLSX.getMaxTextLength();
        if (value.length() > maxLength) {
            int end = maxLength - 1;
            if (Character.isHighSurrogate(value.charAt(end - 1))) {
                end--;
            }
            value = value.substring(0, end) + "…";
        }
        row.createCell(column).setCellValue(value);
    }
}
