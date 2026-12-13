/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */
package org.apache.poi.xddf.usermodel.chart;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertDoesNotThrow;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNotEquals;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import org.apache.poi.ooxml.MicrosoftNamespaces;
import org.apache.poi.ooxml.POIXMLFactory;
import org.apache.poi.ooxml.POIXMLRelation;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.util.TempFile;
import org.apache.poi.xddf.usermodel.ColorSchemeIndex;
import org.apache.poi.xddf.usermodel.PresetColor;
import org.apache.poi.xddf.usermodel.XDDFColorMapping;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.XDDFColor;
import org.apache.poi.xddf.usermodel.XDDFSolidFillProperties;
import org.apache.poi.xssf.XSSFTestDataSamples;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTCatAx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTChartSpace;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBody;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.OutputStream;

class TestXDDFChart {
    @Test
    void testConstruct() {
        // minimal test to cause ooxml-lite to include all the classes in poi-ooxml-lite
        XDDFChart xddfChart = newXDDFChart();

        assertNotNull(xddfChart.getCTChartSpace());
        assertNotNull(xddfChart.getCTPlotArea());
    }

    @Test
    void testView3DPercentRoundTripBug69977() {
        XDDFChart chart = newXDDFChart();
        XDDFView3D view3D = chart.getOrAddView3D();
        assertNull(view3D.getDepthPercent());
        assertNull(view3D.getHPercent());

        view3D.setDepthPercent(50);
        assertEquals(50, view3D.getDepthPercent());
        view3D.setHPercent(150);
        assertEquals(150, view3D.getHPercent());

        // Office also writes these with a trailing percent sign
        chart.getCTChart().getView3D().getDepthPercent().xgetVal().setStringValue("75%");
        assertEquals(75, view3D.getDepthPercent());
        chart.getCTChart().getView3D().getHPercent().xgetVal().setStringValue("20%");
        assertEquals(20, view3D.getHPercent());

        view3D.setDepthPercent(null);
        assertNull(view3D.getDepthPercent());
        view3D.setHPercent(null);
        assertNull(view3D.getHPercent());
    }

    @Test
    void testDoughnutHoleSizeRoundTrip() {
        XDDFChart chart = newXDDFChart();
        XDDFDoughnutChartData data = (XDDFDoughnutChartData) chart.createData(ChartTypes.DOUGHNUT, null, null);
        assertNull(data.getHoleSize());

        data.setHoleSize(50);
        assertEquals(50, data.getHoleSize());

        // Office also writes this with a trailing percent sign
        chart.getCTPlotArea().getDoughnutChartArray(0).getHoleSize().xgetVal().setStringValue("75%");
        assertEquals(75, data.getHoleSize());

        data.setHoleSize(null);
        assertNull(data.getHoleSize());
    }

    @Test
    void testSetMajorUnit() {
        // minimal test to cause ooxml-lite to include all the classes in poi-ooxml-lite
        XDDFChart xddfChart = newXDDFChart();

        XDDFValueAxis xAxis = xddfChart.createValueAxis(AxisPosition.BOTTOM);
        XDDFValueAxis yAxis = xddfChart.createValueAxis(AxisPosition.LEFT);
        assertNotNull(xAxis);
        assertNotNull(yAxis);

        xAxis.setTitle("Seconds Into Run");
        final double xAxisMajorUnits = 300.0;
        xAxis.setMajorUnit(xAxisMajorUnits);
        assertEquals(xAxisMajorUnits, xAxis.getMajorUnit());
        final double yAxisMajorUnits = 100.0;
        yAxis.setMinorUnit(yAxisMajorUnits);
        assertEquals(yAxisMajorUnits, yAxis.getMinorUnit());

        xAxis.setOrientation(AxisOrientation.MAX_MIN);
        assertEquals(AxisOrientation.MAX_MIN, xAxis.getOrientation());
        yAxis.setOrientation(AxisOrientation.MIN_MAX);
        assertEquals(AxisOrientation.MIN_MAX, yAxis.getOrientation());

        xAxis.setCrosses(AxisCrosses.AUTO_ZERO);
        assertEquals(AxisCrosses.AUTO_ZERO, xAxis.getCrosses());

        yAxis.setCrossBetween(AxisCrossBetween.BETWEEN);
        assertEquals(AxisCrossBetween.BETWEEN, yAxis.getCrossBetween());
    }

    @Test
    void testSetExternalId() {
        XDDFChart xddfChart = newXDDFChart();
        CTChartSpace ctChartSpace = xddfChart.getCTChartSpace();

        xddfChart.setExternalId("rid1");
        assertEquals("rid1", ctChartSpace.getExternalData().getId());

        xddfChart.setExternalId("rid2");
        assertEquals("rid2", ctChartSpace.getExternalData().getId());
    }


    @Test
    public void test65016() throws IOException {
        try (XSSFWorkbook wb = XSSFTestDataSamples.openSampleWorkbook("65016.xlsx")) {
            XSSFSheet splitSheet = wb.getSheet("Splits");

            XDDFChart chart = newXDDFChart();
            XDDFChartLegend legend = chart.getOrAddLegend();
            legend.setPosition(LegendPosition.BOTTOM);

            // Use a category axis for the bottom axis.
            XDDFCategoryAxis bottomAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
            XDDFValueAxis leftAxis = chart.createValueAxis(AxisPosition.LEFT);
            leftAxis.setCrosses(AxisCrosses.AUTO_ZERO);

            XDDFLineChartData data = (XDDFLineChartData) chart.createData(ChartTypes.LINE, bottomAxis, leftAxis);

            // starting row 1 to include description
            XDDFNumericalDataSource<Double> xs = XDDFDataSourcesFactory.fromNumericCellRange(splitSheet,
                    new CellRangeAddress(2, 100, 0, 0));
            XDDFNumericalDataSource<Double> ys1 = XDDFDataSourcesFactory.fromNumericCellRange(splitSheet,
                    new CellRangeAddress(2, 100, 1, 1));

            XDDFLineChartData.Series series = (XDDFLineChartData.Series) data.addSeries(xs, ys1);
            assertEquals(series.categoryData.getPointCount(), xs.getPointCount());

            chart.plot(data);

            File file = TempFile.createTempFile("chart20201220", ".xlsx");
            try {
                try (OutputStream out = new FileOutputStream(file)) {
                    wb.write(out);
                }
            } finally {
                assertTrue(!file.exists() || file.delete());
            }
        }
    }

    @Test
    void testBubbleChartWiring() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);

        XDDFChartData data = chart.createData(ChartTypes.BUBBLE, categoryAxis, valueAxis);
        assertInstanceOf(XDDFBubbleChartData.class, data);

        // the plot area is parsed back into bubble chart data
        assertEquals(1, chart.getChartSeries().size());
        assertInstanceOf(XDDFBubbleChartData.class, chart.getChartSeries().get(0));
    }

    @Test
    void testDataTableRoundTrip() {
        XDDFChart chart = newXDDFChart();
        assertNull(chart.getDataTable());

        XDDFDataTable table = chart.getOrCreateDataTable();
        table.setShowKeys(true);
        table.setShowHorizontalBorder(true);
        table.setShowVerticalBorder(false);
        table.getOrCreateShapeProperties().setFillProperties(
            new XDDFSolidFillProperties(XDDFColor.from(PresetColor.RED)));
        assertNotNull(table.getOrCreateTextProperties());

        XDDFDataTable reread = chart.getDataTable();
        assertEquals(Boolean.TRUE, reread.getShowKeys());
        assertEquals(Boolean.TRUE, reread.getShowHorizontalBorder());
        assertEquals(Boolean.FALSE, reread.getShowVerticalBorder());
        assertNotNull(reread.getShapeProperties());

        chart.removeDataTable();
        assertNull(chart.getDataTable());
    }

    @Test
    void testChartSpaceScalars() {
        XDDFChart chart = newXDDFChart();

        assertNull(chart.getRoundedCorners());
        chart.setRoundedCorners(true);
        assertEquals(Boolean.TRUE, chart.getRoundedCorners());
        chart.setRoundedCorners(null);
        assertNull(chart.getRoundedCorners());

        assertNull(chart.getStyle());
        chart.setStyle((short) 12);
        assertEquals(12, chart.getStyle().intValue());
        assertThrows(IllegalArgumentException.class, () -> chart.setStyle((short) 49));
        chart.setStyle(null);
        assertNull(chart.getStyle());

        assertNull(chart.isDate1904());
        chart.setDate1904(true);
        assertEquals(Boolean.TRUE, chart.isDate1904());
        chart.setDate1904(null);
        assertNull(chart.isDate1904());

        assertNull(chart.getExternalId());
        chart.setExternalId("rid1");
        assertEquals("rid1", chart.getExternalId());
    }

    @Test
    void testDataLabelsAndTrendline() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFLineChartData data = (XDDFLineChartData) chart.createData(ChartTypes.LINE, categoryAxis, valueAxis);
        XDDFLineChartData.Series series = (XDDFLineChartData.Series) data.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0}));

        XDDFDataLabels labels = series.getOrCreateDataLabels();
        labels.setShowValue(true);
        labels.setPosition(DataLabelPosition.TOP);
        labels.setSeparator(", ");
        assertEquals(Boolean.TRUE, labels.getShowValue());
        assertEquals(DataLabelPosition.TOP, labels.getPosition());
        assertEquals(", ", labels.getSeparator());

        XDDFDataLabel dataLabel = labels.addDataLabel();
        dataLabel.setIndex(0);
        dataLabel.setPosition(DataLabelPosition.OUTSIDE_END);
        assertEquals(1, labels.countDataLabels());
        assertEquals(0L, labels.getDataLabel(0).getIndex().longValue());
        assertEquals(DataLabelPosition.OUTSIDE_END, labels.getDataLabel(0).getPosition());

        XDDFDataLabels chartLabels = data.getOrCreateDataLabels();
        chartLabels.setShowCategoryName(true);
        assertEquals(Boolean.TRUE, data.getOrCreateDataLabels().getShowCategoryName());

        XDDFTrendline trendline = series.addNewTrendline();
        trendline.setType(TrendlineType.LINEAR);
        trendline.setDisplayEquation(true);
        trendline.setForward(0.5);
        assertEquals(1, series.getTrendlines().size());
        assertEquals(TrendlineType.LINEAR, series.getTrendlines().get(0).getType());
        assertEquals(Boolean.TRUE, series.getTrendlines().get(0).getDisplayEquation());
        assertEquals(0.5, series.getTrendlines().get(0).getForward(), 0);

        XDDFTrendlineLabel trendlineLabel = trendline.getOrCreateTrendlineLabel();
        trendlineLabel.setNumberFormat("0.00");
        trendlineLabel.setSourceLinked(false);
        assertNotNull(trendlineLabel.getOrCreateShapeProperties());
        assertNotNull(trendlineLabel.getOrCreateTextProperties());
        assertEquals("0.00", trendline.getTrendlineLabel().getNumberFormat());
        assertEquals(Boolean.FALSE, trendline.getTrendlineLabel().getSourceLinked());
        trendline.removeTrendlineLabel();
        assertNull(trendline.getTrendlineLabel());

        series.removeTrendline(0);
        assertTrue(series.getTrendlines().isEmpty());
    }

    @Test
    void testAxisSpecificProperties() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFDateAxis dateAxis = chart.createDateAxis(AxisPosition.TOP);

        assertNull(categoryAxis.getCrossesAt());
        categoryAxis.setCrossesAt(5.0);
        assertEquals(5.0, categoryAxis.getCrossesAt(), 0);
        // the crossing point and the crossing type are alternatives
        categoryAxis.setCrosses(AxisCrosses.AUTO_ZERO);
        assertNull(categoryAxis.getCrossesAt());
        categoryAxis.setCrossesAt(7.0);
        categoryAxis.setCrossesAt(null);
        assertNull(categoryAxis.getCrossesAt());

        assertNull(categoryAxis.getTickLabelSkip());
        categoryAxis.setTickLabelSkip(2L);
        assertEquals(2L, categoryAxis.getTickLabelSkip());
        categoryAxis.setTickMarkSkip(3L);
        assertEquals(3L, categoryAxis.getTickMarkSkip());
        categoryAxis.setNoMultiLevelLabels(true);
        assertEquals(Boolean.TRUE, categoryAxis.getNoMultiLevelLabels());
        categoryAxis.setLabelOffset(150);
        assertEquals(150, categoryAxis.getLabelOffset());
        categoryAxis.setLabelOffset(null);
        assertNull(categoryAxis.getLabelOffset());

        assertNull(categoryAxis.getTitle());
        categoryAxis.setTitle("Categories");
        assertNotNull(categoryAxis.getTitle());

        assertNull(dateAxis.getBaseTimeUnit());
        dateAxis.setBaseTimeUnit(TimeUnit.DAYS);
        assertEquals(TimeUnit.DAYS, dateAxis.getBaseTimeUnit());
        dateAxis.setMajorTimeUnit(TimeUnit.MONTHS);
        assertEquals(TimeUnit.MONTHS, dateAxis.getMajorTimeUnit());
        dateAxis.setMinorTimeUnit(TimeUnit.YEARS);
        assertEquals(TimeUnit.YEARS, dateAxis.getMinorTimeUnit());

        assertNull(valueAxis.getDisplayUnits());
        valueAxis.setDisplayUnits(BuiltInUnit.THOUSANDS);
        assertEquals(BuiltInUnit.THOUSANDS, valueAxis.getDisplayUnits());
        valueAxis.setDisplayUnitsCustom(1_000_000.0);
        assertEquals(1_000_000.0, valueAxis.getDisplayUnitsCustom(), 0);
        assertNull(valueAxis.getDisplayUnits());
        valueAxis.setDisplayUnitsCustom(null);
        assertNull(valueAxis.getDisplayUnitsCustom());

        assertNull(valueAxis.getDisplayUnitsLabel());
        XDDFDisplayUnitsLabel unitsLabel = valueAxis.getOrCreateDisplayUnitsLabel();
        assertNotNull(unitsLabel.getOrCreateShapeProperties());
        assertNotNull(unitsLabel.getOrCreateTextProperties());
        assertNotNull(valueAxis.getDisplayUnitsLabel());
        valueAxis.removeDisplayUnitsLabel();
        assertNull(valueAxis.getDisplayUnitsLabel());
    }

    @Test
    void testBubbleChartProperties() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFBubbleChartData data = (XDDFBubbleChartData) chart.createData(ChartTypes.BUBBLE, categoryAxis, valueAxis);

        assertNull(data.getBubble3D());
        data.setBubble3D(true);
        assertEquals(Boolean.TRUE, data.getBubble3D());

        assertNull(data.getBubbleScale());
        data.setBubbleScale(150);
        assertEquals(150, data.getBubbleScale());
        assertThrows(IllegalArgumentException.class, () -> data.setBubbleScale(301));

        data.setShowNegativeBubbles(true);
        assertEquals(Boolean.TRUE, data.getShowNegativeBubbles());

        data.setSizeRepresents(SizeRepresents.WIDTH);
        assertEquals(SizeRepresents.WIDTH, data.getSizeRepresents());
    }

    @Test
    void testLineDecorations() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFLineChartData data = (XDDFLineChartData) chart.createData(ChartTypes.LINE, categoryAxis, valueAxis);

        assertNotNull(data.getOrAddDropLines());
        assertNotNull(data.getOrAddHiLowLines());
        assertNotNull(chart.getCTPlotArea().getLineChartArray(0).getDropLines());
        assertNotNull(chart.getCTPlotArea().getLineChartArray(0).getHiLowLines());

        data.removeDropLines();
        data.removeHiLowLines();
        assertNull(chart.getCTPlotArea().getLineChartArray(0).getDropLines());
        assertNull(chart.getCTPlotArea().getLineChartArray(0).getHiLowLines());
    }

    @Test
    void testAreaErrorBars() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFAreaChartData data = (XDDFAreaChartData) chart.createData(ChartTypes.AREA, categoryAxis, valueAxis);
        XDDFAreaChartData.Series series = (XDDFAreaChartData.Series) data.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0}));

        assertTrue(series.getErrorBars().isEmpty());
        XDDFErrorBars bars = series.addNewErrorBars();
        bars.setErrorDirection(ErrorDirection.Y);
        assertEquals(1, series.getErrorBars().size());
        assertEquals(ErrorDirection.Y, series.getErrorBars().get(0).getErrorDirection());
        series.removeErrorBars(0);
        assertTrue(series.getErrorBars().isEmpty());
    }

    @Test
    void testOfPieChart() {
        XDDFChart chart = newXDDFChart();
        XDDFOfPieChartData data = (XDDFOfPieChartData) chart.createData(ChartTypes.OF_PIE, null, null);
        assertNotNull(data);

        data.setOfPieType(OfPieType.BAR);
        assertEquals(OfPieType.BAR, data.getOfPieType());
        data.setGapWidth(150);
        assertEquals(150, data.getGapWidth());
        data.setSplitType(SplitType.PERCENT);
        assertEquals(SplitType.PERCENT, data.getSplitType());
        data.setSplitPosition(25.0);
        assertEquals(25.0, data.getSplitPosition(), 0);
        data.setSecondPieSize(75);
        assertEquals(75, data.getSecondPieSize());
        assertNotNull(data.getOrAddSeriesLines());

        assertTrue(data.getCustomSplitPoints().isEmpty());
        data.setSplitType(null);
        data.addCustomSplitPoint(3);
        data.addCustomSplitPoint(5);
        assertEquals(java.util.Arrays.asList(3L, 5L), data.getCustomSplitPoints());
        // the split type is set to custom when it isn't set yet
        assertEquals(SplitType.CUSTOM, data.getSplitType());
        data.removeCustomSplitPoint(0);
        assertEquals(java.util.Arrays.asList(5L), data.getCustomSplitPoints());
        data.setCustomSplitPoints(java.util.Arrays.asList(1L, 2L, 4L));
        assertEquals(java.util.Arrays.asList(1L, 2L, 4L), data.getCustomSplitPoints());
        data.setCustomSplitPoints(null);
        assertTrue(data.getCustomSplitPoints().isEmpty());

        assertEquals(1, chart.getChartSeries().size());
        assertInstanceOf(XDDFOfPieChartData.class, chart.getChartSeries().get(0));
    }

    @Test
    void testStockChart() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFStockChartData data = (XDDFStockChartData) chart.createData(ChartTypes.STOCK, categoryAxis, valueAxis);
        assertNotNull(data);

        assertNotNull(data.getOrAddDropLines());
        assertNotNull(data.getOrAddHiLowLines());
        XDDFUpDownBars bars = data.getOrAddUpDownBars();
        bars.setGapWidth(50);
        assertEquals(50, bars.getGapWidth());
        assertNotNull(bars.getOrCreateUpBarsShapeProperties());
        assertNotNull(bars.getOrCreateDownBarsShapeProperties());

        assertEquals(1, chart.getChartSeries().size());
        assertInstanceOf(XDDFStockChartData.class, chart.getChartSeries().get(0));
    }

    @Test
    void testMultiLevelCategories() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFBarChartData data = (XDDFBarChartData) chart.createData(ChartTypes.BAR, categoryAxis, valueAxis);
        XDDFBarChartData.Series series = (XDDFBarChartData.Series) data.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a", "b"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0, 2.0}));

        assertNull(series.getMultiLevelStringReference());
        XDDFMultiLevelStringReference ref = series.getOrCreateMultiLevelStringReference();
        ref.setFormula("Sheet1!$A$1:$B$2");
        // the levels are stored from the innermost to the outermost level
        ref.addLevel(java.util.Arrays.asList("Q1", "Q2"));
        ref.addLevel(java.util.Arrays.asList("2020", "2020"));

        assertEquals("Sheet1!$A$1:$B$2", ref.getFormula());
        assertEquals(2, ref.getLevelCount());
        assertEquals(java.util.Arrays.asList("Q1", "Q2"), ref.getLevel(0));
        assertEquals(java.util.Arrays.asList("2020", "2020"), ref.getLevel(1));

        ref.setLevel(0, java.util.Arrays.asList("Q3"));
        assertEquals(java.util.Arrays.asList("Q3"), ref.getLevel(0));
        ref.removeLevel(1);
        assertEquals(1, ref.getLevelCount());

        // the multi level reference is an alternative to the other category data
        assertFalse(series.getCTBarSer().getCat().isSetStrLit());
    }

    @Test
    void testSurfaceBandFormats() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFSurfaceChartData data = (XDDFSurfaceChartData) chart.createData(ChartTypes.SURFACE, categoryAxis, valueAxis);

        assertEquals(0, data.getBandFormatCount());
        XDDFShapeProperties band = data.addBandFormat(1);
        band.setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(PresetColor.GREEN)));
        assertEquals(1, data.getBandFormatCount());
        assertNotNull(data.getBandFormat(0));
        data.removeBandFormat(0);
        assertEquals(0, data.getBandFormatCount());
    }

    @Test
    void testPictureOptions() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFBarChartData data = (XDDFBarChartData) chart.createData(ChartTypes.BAR, categoryAxis, valueAxis);
        XDDFBarChartData.Series series = (XDDFBarChartData.Series) data.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0}));

        assertNull(series.getPictureOptions());
        XDDFPictureOptions options = series.getOrCreatePictureOptions();
        options.setApplyToFront(true);
        options.setPictureFormat(PictureFormat.STACK);
        options.setPictureStackUnit(2.0);

        assertEquals(Boolean.TRUE, series.getPictureOptions().getApplyToFront());
        assertEquals(PictureFormat.STACK, series.getPictureOptions().getPictureFormat());
        assertEquals(2.0, series.getPictureOptions().getPictureStackUnit(), 0);
    }

    @Test
    void testPivotSourceAndFormats() {
        XDDFChart chart = newXDDFChart();
        assertNull(chart.getPivotSource());
        XDDFPivotSource source = chart.getOrCreatePivotSource();
        source.setName("PivotTable1");
        source.setFormatId(5L);
        assertEquals("PivotTable1", chart.getPivotSource().getName());
        assertEquals(5L, chart.getPivotSource().getFormatId());
        chart.removePivotSource();
        assertNull(chart.getPivotSource());

        assertEquals(0, chart.getPivotFormatCount());
        XDDFPivotFormat format = chart.addPivotFormat(2);
        assertEquals(2, format.getIndex());
        assertNotNull(format.getOrCreateShapeProperties());
        assertNotNull(format.getOrCreateTextProperties());
        assertNotNull(format.getOrCreateDataLabel());
        assertEquals(1, chart.getPivotFormatCount());
        chart.removePivotFormat(0);
        assertEquals(0, chart.getPivotFormatCount());
    }

    @Test
    void testChartSpaceLanguageAndColorMapping() {
        XDDFChart chart = newXDDFChart();
        assertNull(chart.getLanguage());
        chart.setLanguage("en-US");
        assertEquals("en-US", chart.getLanguage());
        chart.setLanguage(null);
        assertNull(chart.getLanguage());

        assertNull(chart.getColorMappingOverride());
        XDDFColorMapping mapping = chart.getOrCreateColorMappingOverride();
        mapping.setAccent1(ColorSchemeIndex.ACCENT_3);
        assertEquals(ColorSchemeIndex.ACCENT_3, chart.getColorMappingOverride().getAccent1());
    }

    @Test
    void testExtensionList() {
        XDDFChartExtensionList extensions = new XDDFChartExtensionList();
        assertEquals(0, extensions.getExtensions().size());
        extensions.addExtension("http://example.com/ext");
        assertEquals(1, extensions.getExtensions().size());
        assertEquals("http://example.com/ext", extensions.getExtensions().get(0).getUri());
    }

    @Test
    void test2012ExtensionInDataLabels() throws IOException {
        // Excel writes a c15:showLeaderLines extension in the data labels of this file
        try (XSSFWorkbook wb = XSSFTestDataSamples.openSampleWorkbook("simple-monthly-budget.xlsx")) {
            javax.xml.namespace.QName showLeaderLines = new javax.xml.namespace.QName(
                MicrosoftNamespaces.NS_DRAWING_2012_CHART, "showLeaderLines");
            boolean found = false;
            for (int s = 0; s < wb.getNumberOfSheets() && !found; s++) {
                for (var chart : wb.getSheetAt(s).createDrawingPatriarch().getCharts()) {
                    for (XDDFChartData data : chart.getChartSeries()) {
                        if (data instanceof XDDFBarChartData barData) {
                            for (int i = 0; i < data.getSeriesCount(); i++) {
                                XDDFDataLabels labels = ((XDDFBarChartData.Series) barData.getSeries(i)).getOrCreateDataLabels();
                                XDDFChartExtensionList extensions = labels.getExtensionList();
                                if (extensions != null) {
                                    var content = extensions.findExtensionContent(showLeaderLines);
                                    if (content.isPresent()) {
                                        assertEquals(Boolean.FALSE,
                                            ((org.openxmlformats.schemas.drawingml.x2006.chart.CTBoolean) content.get()).getVal());
                                        assertEquals("{CE6537A1-D6FC-4f65-9D91-7224C49458BB}",
                                            extensions.findExtension(showLeaderLines).orElseThrow().getUri());
                                        found = true;
                                        break;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            assertTrue(found, "c15:showLeaderLines extension not found");
        }
    }

    @Test
    void testChartTextDefaultsFromTxPr() {
        XDDFChart chart = newXDDFChart();

        // the chart level defaults are written by Excel into the paragraph of chartSpace/txPr
        CTTextBody txPr = chart.getCTChartSpace().addNewTxPr();
        txPr.addNewBodyPr();
        txPr.addNewP().addNewPPr().addNewDefRPr().setSz(1400);

        // axis titles inherit them
        XDDFCategoryAxis axis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        axis.setTitle("Category");
        var titleRun = axis.getTitle().getBody().getParagraph(0).getTextRuns().get(0);
        assertEquals(14.0, titleRun.getFontSize(), 0);

        // ... and the chart level data labels, including their individual labels
        XDDFBarChartData data = (XDDFBarChartData) chart.createData(ChartTypes.BAR, axis,
            chart.createValueAxis(AxisPosition.LEFT));
        var labelsRun = data.getOrCreateDataLabels().getOrCreateTextProperties()
            .addNewParagraph().appendRegularRun("label");
        assertEquals(14.0, labelsRun.getFontSize(), 0);

        var labelRun = data.getOrCreateDataLabels().addDataLabel().getOrCreateTextProperties()
            .addNewParagraph().appendRegularRun("label");
        assertEquals(14.0, labelRun.getFontSize(), 0);

        // an axis that isn't created by a chart has no chart level defaults
        XDDFCategoryAxis standalone = new XDDFCategoryAxis(CTCatAx.Factory.newInstance());
        standalone.setTitle("Category");
        var standaloneRun = standalone.getTitle().getBody().getParagraph(0).getTextRuns().get(0);
        assertEquals(11.0, standaloneRun.getFontSize(), 0); // the default font size
    }

    @Test
    void testChartExtensionList() {
        XDDFChart chart = newXDDFChart();
        assertNull(chart.getExtensionList());

        XDDFChartExtensionList extensions = chart.getOrCreateExtensionList();
        assertEquals(0, extensions.getExtensions().size());
        assertNotNull(chart.getExtensionList());

        // setting the currently attached list must not throw
        chart.setExtensionList(chart.getExtensionList());
        assertNotNull(chart.getExtensionList());

        chart.setExtensionList(null);
        assertNull(chart.getExtensionList());

        chart.getOrCreateExtensionList();
        chart.removeExtensionList();
        assertNull(chart.getExtensionList());
    }

    @Test
    void testSecondaryAxes() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis1 = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis1 = chart.createValueAxis(AxisPosition.LEFT);
        chart.createData(ChartTypes.BAR, categoryAxis1, valueAxis1);

        XDDFCategoryAxis categoryAxis2 = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis2 = chart.createValueAxis(AxisPosition.RIGHT);
        valueAxis2.setCrosses(AxisCrosses.MAX);
        chart.createData(ChartTypes.LINE, categoryAxis2, valueAxis2);

        XDDFChartData bar = chart.getChartSeries().get(0);
        XDDFChartData line = chart.getChartSeries().get(1);
        assertNotEquals(bar.getCategoryAxis().getId(), line.getCategoryAxis().getId());
        assertNotEquals(bar.getValueAxes().get(0).getId(), line.getValueAxes().get(0).getId());
    }

    @Test
    void testPrintSettings() {
        XDDFChart chart = newXDDFChart();
        assertNull(chart.getPrintSettings());

        XDDFPrintSettings settings = chart.getOrCreatePrintSettings();
        XDDFPageMargins margins = settings.getOrCreatePageMargins();
        margins.setLeft(1.0);
        margins.setRight(2.0);
        margins.setTop(3.0);
        margins.setBottom(4.0);
        margins.setHeader(0.5);
        margins.setFooter(0.25);

        XDDFPageSetup setup = settings.getOrCreatePageSetup();
        setup.setOrientation(PageSetupOrientation.LANDSCAPE);
        setup.setPaperSize(9L);
        setup.setCopies(2L);
        setup.setBlackAndWhite(true);
        setup.setHorizontalDpi(300);

        XDDFHeaderFooter headerFooter = settings.getOrCreateHeaderFooter();
        headerFooter.setOddHeader("header");
        headerFooter.setOddFooter("footer");
        headerFooter.setDifferentFirst(true);

        XDDFPrintSettings reread = chart.getPrintSettings();
        assertEquals(1.0, reread.getPageMargins().getLeft(), 0);
        assertEquals(4.0, reread.getPageMargins().getBottom(), 0);
        assertEquals(PageSetupOrientation.LANDSCAPE, reread.getPageSetup().getOrientation());
        assertEquals(9L, reread.getPageSetup().getPaperSize());
        assertEquals(2L, reread.getPageSetup().getCopies());
        assertEquals(Boolean.TRUE, reread.getPageSetup().isBlackAndWhite());
        assertEquals(300, reread.getPageSetup().getHorizontalDpi());
        assertEquals("header", reread.getHeaderFooter().getOddHeader());
        assertEquals("footer", reread.getHeaderFooter().getOddFooter());
        assertEquals(Boolean.TRUE, reread.getHeaderFooter().getDifferentFirst());

        chart.removePrintSettings();
        assertNull(chart.getPrintSettings());
    }

    @Test
    void testShowDataLabelsOverMaximumAndPlotAreaShapeProperties() {
        XDDFChart chart = newXDDFChart();

        assertNull(chart.getShowDataLabelsOverMaximum());
        chart.setShowDataLabelsOverMaximum(true);
        assertEquals(Boolean.TRUE, chart.getShowDataLabelsOverMaximum());
        chart.setShowDataLabelsOverMaximum(false);
        assertEquals(Boolean.FALSE, chart.getShowDataLabelsOverMaximum());
        chart.setShowDataLabelsOverMaximum(null);
        assertNull(chart.getShowDataLabelsOverMaximum());

        assertNull(chart.getShapeProperties());
        chart.getOrAddShapeProperties().setFillProperties(
            new XDDFSolidFillProperties(XDDFColor.from(PresetColor.RED)));
        assertNotNull(chart.getShapeProperties());
        chart.deleteShapeProperties();
        assertNull(chart.getShapeProperties());
    }

    @Test
    void testTitleLayoutShapePropertiesAndExtensionList() {
        XDDFChart chart = newXDDFChart();
        chart.setTitleText("title");
        XDDFTitle title = chart.getTitle();
        assertNotNull(title);

        assertNull(title.getOverlay());
        title.setOverlay(true);
        assertEquals(Boolean.TRUE, title.getOverlay());
        title.setOverlay(null);
        assertNull(title.getOverlay());

        // setting the text creates a layout
        assertNotNull(title.getLayout());
        title.removeLayout();
        assertNull(title.getLayout());
        title.getOrAddLayout().getOrAddManualLayout().setX(0.25);
        assertEquals(0.25, title.getLayout().getManualLayout().getX());

        assertNull(title.getShapeProperties());
        title.getOrCreateShapeProperties().setFillProperties(
            new XDDFSolidFillProperties(XDDFColor.from(PresetColor.BLUE)));
        assertNotNull(title.getShapeProperties());
        title.removeShapeProperties();
        assertNull(title.getShapeProperties());

        assertNull(title.getExtensionList());
        XDDFChartExtensionList list = title.getOrCreateExtensionList();
        assertNotNull(title.getExtensionList());
        title.setExtensionList(list);
        assertNotNull(title.getExtensionList());
        title.setExtensionList(null);
        assertNull(title.getExtensionList());
        title.removeExtensionList();
        assertNull(title.getExtensionList());
    }

    @Test
    void testDataLabelFields() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFLineChartData data = (XDDFLineChartData) chart.createData(ChartTypes.LINE, categoryAxis, valueAxis);
        XDDFLineChartData.Series series = (XDDFLineChartData.Series) data.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0}));
        XDDFDataLabel label = series.getOrCreateDataLabels().addDataLabel();

        assertNull(label.getShowValue());
        label.setShowValue(true);
        assertEquals(Boolean.TRUE, label.getShowValue());
        label.setShowValue(null);
        assertNull(label.getShowValue());

        label.setShowLegendKey(true);
        label.setShowCategoryName(true);
        label.setShowSeriesName(false);
        label.setShowPercent(true);
        label.setShowBubbleSize(false);
        assertEquals(Boolean.TRUE, label.getShowLegendKey());
        assertEquals(Boolean.TRUE, label.getShowCategoryName());
        assertEquals(Boolean.FALSE, label.getShowSeriesName());
        assertEquals(Boolean.TRUE, label.getShowPercent());
        assertEquals(Boolean.FALSE, label.getShowBubbleSize());

        assertNull(label.getSeparator());
        label.setSeparator("; ");
        assertEquals("; ", label.getSeparator());
        label.setSeparator(null);
        assertNull(label.getSeparator());

        assertNull(label.getLayout());
        label.getOrAddLayout().getOrAddManualLayout().setX(0.5);
        assertEquals(0.5, label.getLayout().getManualLayout().getX());
        label.removeLayout();
        assertNull(label.getLayout());

        assertNull(label.getNumberFormat());
        label.setNumberFormat("0.0%");
        assertEquals("0.0%", label.getNumberFormat());
        label.setNumberFormat(null);
        assertNull(label.getNumberFormat());
    }

    @Test
    void testSeriesShapeProperties() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        XDDFBarChartData data = (XDDFBarChartData) chart.createData(ChartTypes.BAR, categoryAxis, valueAxis);
        XDDFBarChartData.Series series = (XDDFBarChartData.Series) data.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0}));

        assertNull(series.getShapeProperties());
        series.setShapeProperties(new XDDFShapeProperties());
        assertNotNull(series.getShapeProperties());

        // setting the currently attached properties must not throw
        assertDoesNotThrow(() -> series.setShapeProperties(series.getShapeProperties()));
        assertNotNull(series.getShapeProperties());

        series.setShapeProperties(null);
        assertNull(series.getShapeProperties());
    }

    @Test
    void testBarShapeAndBubbleInvertIfNegative() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);

        XDDFBarChartData bar = (XDDFBarChartData) chart.createData(ChartTypes.BAR, categoryAxis, valueAxis);
        XDDFBarChartData.Series barSeries = (XDDFBarChartData.Series) bar.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0}));
        assertNull(barSeries.getShape());
        barSeries.setShape(Shape.CYLINDER);
        assertEquals(Shape.CYLINDER, barSeries.getShape());
        barSeries.setShape(null);
        assertNull(barSeries.getShape());

        XDDFBubbleChartData bubble = (XDDFBubbleChartData) chart.createData(ChartTypes.BUBBLE, categoryAxis, valueAxis);
        XDDFBubbleChartData.Series bubbleSeries = (XDDFBubbleChartData.Series) bubble.addSeries(
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0, 2.0}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1.0, 2.0}));
        assertNull(bubbleSeries.getInvertIfNegative());
        bubbleSeries.setInvertIfNegative(true);
        assertEquals(Boolean.TRUE, bubbleSeries.getInvertIfNegative());
        bubbleSeries.setInvertIfNegative(null);
        assertNull(bubbleSeries.getInvertIfNegative());
    }

    @Test
    void testSeriesExtensionLists() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis categoryAxis = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis valueAxis = chart.createValueAxis(AxisPosition.LEFT);
        String[] categories = {"a"};
        Double[] values = {1.0};

        XDDFAreaChartData area = (XDDFAreaChartData) chart.createData(ChartTypes.AREA, categoryAxis, valueAxis);
        XDDFAreaChartData.Series areaSeries = (XDDFAreaChartData.Series) area.addSeries(
            XDDFDataSourcesFactory.fromArray(categories), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(areaSeries::getExtensionList, areaSeries::getOrCreateExtensionList,
            areaSeries::setExtensionList, areaSeries::removeExtensionList);

        XDDFBarChartData bar = (XDDFBarChartData) chart.createData(ChartTypes.BAR, categoryAxis, valueAxis);
        XDDFBarChartData.Series barSeries = (XDDFBarChartData.Series) bar.addSeries(
            XDDFDataSourcesFactory.fromArray(categories), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(barSeries::getExtensionList, barSeries::getOrCreateExtensionList,
            barSeries::setExtensionList, barSeries::removeExtensionList);

        XDDFBubbleChartData bubble = (XDDFBubbleChartData) chart.createData(ChartTypes.BUBBLE, categoryAxis, valueAxis);
        XDDFBubbleChartData.Series bubbleSeries = (XDDFBubbleChartData.Series) bubble.addSeries(
            XDDFDataSourcesFactory.fromArray(values), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(bubbleSeries::getExtensionList, bubbleSeries::getOrCreateExtensionList,
            bubbleSeries::setExtensionList, bubbleSeries::removeExtensionList);

        XDDFLineChartData line = (XDDFLineChartData) chart.createData(ChartTypes.LINE, categoryAxis, valueAxis);
        XDDFLineChartData.Series lineSeries = (XDDFLineChartData.Series) line.addSeries(
            XDDFDataSourcesFactory.fromArray(categories), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(lineSeries::getExtensionList, lineSeries::getOrCreateExtensionList,
            lineSeries::setExtensionList, lineSeries::removeExtensionList);

        XDDFPieChartData pie = (XDDFPieChartData) chart.createData(ChartTypes.PIE, null, null);
        XDDFPieChartData.Series pieSeries = (XDDFPieChartData.Series) pie.addSeries(
            XDDFDataSourcesFactory.fromArray(categories), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(pieSeries::getExtensionList, pieSeries::getOrCreateExtensionList,
            pieSeries::setExtensionList, pieSeries::removeExtensionList);

        XDDFRadarChartData radar = (XDDFRadarChartData) chart.createData(ChartTypes.RADAR, categoryAxis, valueAxis);
        XDDFRadarChartData.Series radarSeries = (XDDFRadarChartData.Series) radar.addSeries(
            XDDFDataSourcesFactory.fromArray(categories), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(radarSeries::getExtensionList, radarSeries::getOrCreateExtensionList,
            radarSeries::setExtensionList, radarSeries::removeExtensionList);

        XDDFScatterChartData scatter = (XDDFScatterChartData) chart.createData(ChartTypes.SCATTER, valueAxis, valueAxis);
        XDDFScatterChartData.Series scatterSeries = (XDDFScatterChartData.Series) scatter.addSeries(
            XDDFDataSourcesFactory.fromArray(values), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(scatterSeries::getExtensionList, scatterSeries::getOrCreateExtensionList,
            scatterSeries::setExtensionList, scatterSeries::removeExtensionList);

        XDDFSurfaceChartData surface = (XDDFSurfaceChartData) chart.createData(ChartTypes.SURFACE, categoryAxis, valueAxis);
        XDDFSurfaceChartData.Series surfaceSeries = (XDDFSurfaceChartData.Series) surface.addSeries(
            XDDFDataSourcesFactory.fromArray(categories), XDDFDataSourcesFactory.fromArray(values));
        assertExtensionList(surfaceSeries::getExtensionList, surfaceSeries::getOrCreateExtensionList,
            surfaceSeries::setExtensionList, surfaceSeries::removeExtensionList);
    }

    private void assertExtensionList(
            java.util.function.Supplier<XDDFChartExtensionList> getter,
            java.util.function.Supplier<XDDFChartExtensionList> creator,
            java.util.function.Consumer<XDDFChartExtensionList> setter,
            Runnable remover) {
        assertNull(getter.get());
        assertNotNull(creator.get());
        assertNotNull(getter.get());
        setter.accept(null);
        assertNull(getter.get());
        creator.get();
        remover.run();
        assertNull(getter.get());
    }

    private XDDFChart newXDDFChart() {
        return new XDDFChart() {
            @Override
            protected POIXMLRelation getChartRelation() {
                return null;
            }

            @Override
            protected POIXMLRelation getChartWorkbookRelation() {
                return null;
            }

            @Override
            protected POIXMLFactory getChartFactory() {
                return null;
            }
        };
    }
}
