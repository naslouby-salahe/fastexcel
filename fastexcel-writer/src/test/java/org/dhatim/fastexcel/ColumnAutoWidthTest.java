/*
 * Copyright 2026 Dhatim.
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *      http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */
package org.dhatim.fastexcel;

import org.apache.commons.compress.archivers.zip.ZipFile;
import org.apache.commons.compress.utils.SeekableInMemoryByteChannel;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.nio.charset.StandardCharsets;
import java.util.function.Consumer;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.within;

class ColumnAutoWidthTest {

    private Font savedDefaultFont;

    @BeforeEach
    void setUp() {
        savedDefaultFont = Font.DEFAULT;
        Font.DEFAULT = new Font(false, false, false, "Calibri", BigDecimal.valueOf(11.0), "FF000000", false);
    }

    @AfterEach
    void tearDown() {
        Font.DEFAULT = savedDefaultFont;
    }

    private static double expectedWidth(double scaledLength) {
        return Math.min(Worksheet.MAX_COL_WIDTH, (int) ((scaledLength * 7 + 10) / 7.0 * 256) / 256.0);
    }

    private static String generateSheetXml(Consumer<Workbook> consumer) throws IOException {
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        Workbook wb = new Workbook(out, "Test", "1.0");
        consumer.accept(wb);
        wb.finish();
        try (ZipFile zip = ZipFile.builder().setSeekableByteChannel(new SeekableInMemoryByteChannel(out.toByteArray())).get();
             InputStream is = zip.getInputStream(zip.getEntry("xl/worksheets/sheet1.xml"))) {
            ByteArrayOutputStream xml = new ByteArrayOutputStream();
            byte[] buf = new byte[4096];
            int read;
            while ((read = is.read(buf)) != -1) {
                xml.write(buf, 0, read);
            }
            return new String(xml.toByteArray(), StandardCharsets.UTF_8);
        }
    }

    private static Double extractColWidth(String sheetXml, int zeroBasedCol) {
        int col = zeroBasedCol + 1;
        Pattern p = Pattern.compile("<col min=\"" + col + "\" max=\"" + col + "\" width=\"([0-9.]+)\"");
        Matcher m = p.matcher(sheetXml);
        return m.find() ? Double.parseDouble(m.group(1)) : null;
    }

    @Test
    void autoSizeAccountsForLargerCellFontSize() throws IOException {
        String text = "Hello World, this is a test";
        String sheetXml = generateSheetXml(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.value(0, 0, text);
            ws.value(0, 1, text);
            ws.style(0, 1).fontSize(14).set();
            ws.value(0, 2, text);
            ws.style(0, 2).fontSize(22).set();
            // Short text that exceeds DEFAULT_COL_WIDTH only because of large font size
            ws.value(0, 3, "Short");
            ws.style(0, 3).fontSize(24).set();
        });

        Double w0 = extractColWidth(sheetXml, 0);
        Double w1 = extractColWidth(sheetXml, 1);
        Double w2 = extractColWidth(sheetXml, 2);
        Double w3 = extractColWidth(sheetXml, 3);

        assertThat(w0).isNotNull().isCloseTo(expectedWidth(text.length()), within(1e-9));
        assertThat(w1).isNotNull().isCloseTo(expectedWidth(text.length() * (14.0 / 11.0)), within(1e-9));
        assertThat(w2).isNotNull().isCloseTo(expectedWidth(text.length() * (22.0 / 11.0)), within(1e-9));
        assertThat(w3).isNotNull().isCloseTo(expectedWidth(5 * (24.0 / 11.0)), within(1e-9));
        assertThat(w1).isGreaterThan(w0);
        assertThat(w2).isGreaterThan(w1);
    }

    @Test
    void autoSizeAccountsForSmallerCellFontSize() throws IOException {
        String text = "A fairly long text value in a cell";
        String sheetXml = generateSheetXml(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.value(0, 0, text);
            ws.value(0, 1, text);
            ws.style(0, 1).fontSize(8).set();
        });

        Double w0 = extractColWidth(sheetXml, 0);
        Double w1 = extractColWidth(sheetXml, 1);

        assertThat(w0).isNotNull().isCloseTo(expectedWidth(text.length()), within(1e-9));
        assertThat(w1).isNotNull().isCloseTo(expectedWidth(text.length() * (8.0 / 11.0)), within(1e-9));
        assertThat(w1).isLessThan(w0);
    }

    @Test
    void autoSizeAccountsForColumnStyleFontSize() throws IOException {
        String text = "Column styled text";
        String sheetXml = generateSheetXml(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.style(0).fontSize(16).set();
            ws.value(0, 0, text);

            ws.style(1).fontSize(16).set();
            ws.value(0, 1, text);
            ws.style(0, 1).fontSize(22).set();
        });

        Double w0 = extractColWidth(sheetXml, 0);
        Double w1 = extractColWidth(sheetXml, 1);

        assertThat(w0).isNotNull().isCloseTo(expectedWidth(text.length() * (16.0 / 11.0)), within(1e-9));
        assertThat(w1).isNotNull().isCloseTo(expectedWidth(text.length() * (22.0 / 11.0)), within(1e-9));
    }

    @Test
    void autoSizeScalesRelativeToGlobalDefaultFontSize() throws IOException {
        String text = "Global default font test";
        String sheetXml = generateSheetXml(wb -> {
            wb.setGlobalDefaultFont("Arial", 16);
            Worksheet ws = wb.newWorksheet("Sheet1");
            ws.value(0, 0, text);
            ws.value(0, 1, text);
            ws.style(0, 1).fontSize(24).set();
        });

        Double w0 = extractColWidth(sheetXml, 0);
        Double w1 = extractColWidth(sheetXml, 1);

        assertThat(w0).isNotNull().isCloseTo(expectedWidth(text.length()), within(1e-9));
        assertThat(w1).isNotNull().isCloseTo(expectedWidth(text.length() * (24.0 / 16.0)), within(1e-9));
        assertThat(w1).isGreaterThan(w0);
    }

    @Test
    void autoSizeAccountsForRichTextRunFontSizes() throws IOException {
        String sheetXml = generateSheetXml(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            RichText rt = RichText.builder()
                    .run("LargeRunText").fontSize(22).end()
                    .run("InheritedRun").end()
                    .build();
            ws.inlineString(0, 0, rt);
            ws.style(0, 0).fontSize(14).set();

            ws.inlineString(0, 1, RichText.builder().build());
        });

        double expectedScaled = "LargeRunText".length() * (22.0 / 11.0)
                + "InheritedRun".length() * (14.0 / 11.0);
        assertThat(extractColWidth(sheetXml, 0)).isNotNull().isCloseTo(expectedWidth(expectedScaled), within(1e-9));
        assertThat(extractColWidth(sheetXml, 1)).isNull();
    }

    @Test
    void autoSizePreservesExplicitWidthHiddenRowsMergedCellsFormulasAndSparseRows() throws IOException {
        String sheetXml = generateSheetXml(wb -> {
            Worksheet ws = wb.newWorksheet("Sheet1");
            // Leave row 0 null (sparse rows) and ragged rows
            ws.value(1, 0, "Visible cell text");
            ws.style(1, 0).fontSize(14).set();

            // Hidden row with very long large-font text must be ignored
            ws.value(2, 0, "Very long hidden row text that should not affect width");
            ws.style(2, 0).fontSize(30).set();
            ws.hideRow(2);

            // Merged cell with very long large-font text must be ignored
            ws.value(3, 0, "Very long merged cell text that should not affect width");
            ws.style(3, 0).fontSize(30).set();
            ws.range(3, 0, 3, 1).merge();

            // Formula cell must be ignored
            ws.formula(4, 0, "SUM(A1:A1000000000000000)");
            ws.style(4, 0).fontSize(30).set();

            // Explicit width overrides auto-size even with huge font
            ws.value(1, 2, "Explicit width column text");
            ws.style(1, 2).fontSize(40).set();
            ws.width(2, 12.5);
        });

        assertThat(extractColWidth(sheetXml, 0))
                .isNotNull()
                .isCloseTo(expectedWidth("Visible cell text".length() * (14.0 / 11.0)), within(1e-9));
        assertThat(extractColWidth(sheetXml, 2)).isNotNull().isCloseTo(12.5, within(1e-9));
    }
}
