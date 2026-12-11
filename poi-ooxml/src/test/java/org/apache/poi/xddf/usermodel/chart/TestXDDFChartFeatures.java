/* ====================================================================
   Licensed to the Apache Software Foundation (ASF) under one or more
   contributor license agreements.  See the NOTICE file distributed with
   this work for additional information regarding copyright ownership.
   The ASF licenses this file to You under the Apache License, Version 2.0
   (the "License"); you may not use this file except in compliance with
   the License.  You may obtain a copy of the License at

       http://www.apache.org/licenses/LICENSE-2.0

   Unless required by applicable law or agreed to in writing, software
   distributed under the License is distributed on an "AS IS" BASIS,
   WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
   See the License for the specific language governing permissions and
   limitations under the License.
==================================================================== */

package org.apache.poi.xddf.usermodel.chart;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.util.List;

import org.apache.poi.ooxml.POIXMLFactory;
import org.apache.poi.ooxml.POIXMLRelation;
import org.junit.jupiter.api.Test;

class TestXDDFChartFeatures {

    @Test
    void testBubbleChartCreationAxesAndProperties() {
        XDDFChart chart = newXDDFChart();
        XDDFValueAxis xAxis = chart.createValueAxis(AxisPosition.BOTTOM);
        XDDFValueAxis yAxis = chart.createValueAxis(AxisPosition.LEFT);

        XDDFBubbleChartData data = (XDDFBubbleChartData) chart.createData(ChartTypes.BUBBLE, xAxis, yAxis);
        assertNotNull(data);
        // both dimensions of a bubble chart are value axes
        assertEquals(2, data.getValueAxes().size());
        assertTrue(data.getValueAxes().contains(xAxis));
        assertTrue(data.getValueAxes().contains(yAxis));
        assertNull(data.getCategoryAxis());

        data.setBubbleScale(150);
        assertEquals(150, data.getBubbleScale());
        data.setShowNegativeBubbles(true);
        assertEquals(Boolean.TRUE, data.getShowNegativeBubbles());
        data.setSizeRepresents(SizeRepresents.WIDTH);
        assertEquals(SizeRepresents.WIDTH, data.getSizeRepresents());
        data.setBubble3D(true);
        assertEquals(Boolean.TRUE, data.getBubble3D());

        List<XDDFChartData> parsed = chart.getChartSeries();
        assertEquals(1, parsed.size());
        assertInstanceOf(XDDFBubbleChartData.class, parsed.get(0));
        assertEquals(2, parsed.get(0).getValueAxes().size());
    }

    @Test
    void testOfPieAndStockCreation() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis category = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis values = chart.createValueAxis(AxisPosition.LEFT);

        XDDFOfPieChartData ofPie = (XDDFOfPieChartData) chart.createData(ChartTypes.OF_PIE, null, null);
        assertNotNull(ofPie);
        assertNull(ofPie.getOfPieType());
        ofPie.setOfPieType(OfPieType.BAR);
        assertEquals(OfPieType.BAR, ofPie.getOfPieType());
        ofPie.setGapWidth(150);
        assertEquals(150, ofPie.getGapWidth());
        ofPie.setSecondPieSize(75);
        assertEquals(75, ofPie.getSecondPieSize());
        // adding a custom split point sets the split type only if it isn't set yet
        ofPie.addCustomSplitPoint(2);
        assertEquals(List.of(2L), ofPie.getCustomSplitPoints());
        assertEquals(SplitType.CUSTOM, ofPie.getSplitType());
        ofPie.removeCustomSplitPoint(0);
        assertTrue(ofPie.getCustomSplitPoints().isEmpty());
        ofPie.setSplitType(SplitType.PERCENT);
        assertEquals(SplitType.PERCENT, ofPie.getSplitType());
        ofPie.setSplitPosition(25d);
        assertEquals(25d, ofPie.getSplitPosition().doubleValue());
        ofPie.addCustomSplitPoint(1);
        assertEquals(SplitType.PERCENT, ofPie.getSplitType());
        assertNotNull(ofPie.getOrAddSeriesLines());
        ofPie.removeSeriesLines();
        assertThrows(IllegalArgumentException.class, () -> ofPie.setGapWidth(501));

        XDDFStockChartData stock = (XDDFStockChartData) chart.createData(ChartTypes.STOCK, category, values);
        assertNotNull(stock);
        assertEquals(1, stock.getValueAxes().size());
        assertEquals(category, stock.getCategoryAxis());
        assertNotNull(stock.getOrAddHiLowLines());
        assertNotNull(stock.getOrAddDropLines());
        assertNotNull(stock.getOrAddUpDownBars());
        stock.removeUpDownBars();

        List<XDDFChartData> parsed = chart.getChartSeries();
        assertEquals(2, parsed.size());
        assertTrue(parsed.stream().anyMatch(XDDFOfPieChartData.class::isInstance));
        XDDFStockChartData parsedStock = (XDDFStockChartData) parsed.stream()
            .filter(XDDFStockChartData.class::isInstance).findFirst().orElseThrow();
        assertEquals(1, parsedStock.getValueAxes().size());
        assertEquals(values.getId(), parsedStock.getValueAxes().get(0).getId());
        assertEquals(category.getId(), parsedStock.getCategoryAxis().getId());
    }

    @Test
    void testAxisCommonProperties() {
        XDDFChart chart = newXDDFChart();
        XDDFValueAxis xAxis = chart.createValueAxis(AxisPosition.BOTTOM);
        XDDFValueAxis yAxis = chart.createValueAxis(AxisPosition.LEFT);

        assertEquals(yAxis.getId(), xAxis.getCrossAxisId());
        assertEquals(xAxis.getId(), yAxis.getCrossAxisId());

        assertNull(xAxis.getCrossesAt());
        xAxis.setCrossesAt(3.5);
        assertEquals(3.5, xAxis.getCrossesAt());
        xAxis.setCrossesAt(null);
        assertNull(xAxis.getCrossesAt());

        assertNull(xAxis.getExtensionList());
        assertNotNull(xAxis.getOrCreateExtensionList());
        assertNotNull(xAxis.getExtensionList());
        xAxis.removeExtensionList();
        assertNull(xAxis.getExtensionList());
    }

    @Test
    void testCategoryAxisProperties() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis axis = chart.createCategoryAxis(AxisPosition.BOTTOM);

        assertEquals(Boolean.FALSE, axis.getAuto());
        axis.setAuto(true);
        assertEquals(Boolean.TRUE, axis.getAuto());
        axis.setAuto(null);
        assertNull(axis.getAuto());

        // lblalgn isn't written on creation
        assertEquals(AxisLabelAlignment.CENTER, axis.getLabelAlignment());
        axis.setLabelAlignment(AxisLabelAlignment.LEFT);
        assertEquals(AxisLabelAlignment.LEFT, axis.getLabelAlignment());

        assertNull(axis.getLabelOffset());
        axis.setLabelOffset(50);
        assertEquals(50, axis.getLabelOffset());
        axis.setLabelOffset(null);
        assertNull(axis.getLabelOffset());
        assertThrows(IllegalArgumentException.class, () -> axis.setLabelOffset(1001));

        assertNull(axis.getTickLabelSkip());
        axis.setTickLabelSkip(2L);
        assertEquals(2L, axis.getTickLabelSkip().longValue());
        axis.setTickLabelSkip(null);
        assertNull(axis.getTickLabelSkip());

        assertNull(axis.getTickMarkSkip());
        axis.setTickMarkSkip(3L);
        assertEquals(3L, axis.getTickMarkSkip().longValue());
        axis.setTickMarkSkip(null);
        assertNull(axis.getTickMarkSkip());

        assertNull(axis.getNoMultiLevelLabels());
        axis.setNoMultiLevelLabels(true);
        assertEquals(Boolean.TRUE, axis.getNoMultiLevelLabels());
        axis.setNoMultiLevelLabels(null);
        assertNull(axis.getNoMultiLevelLabels());
    }

    @Test
    void testDateAndSeriesAxisProperties() {
        XDDFChart chart = newXDDFChart();
        XDDFDateAxis date = chart.createDateAxis(AxisPosition.BOTTOM);

        assertEquals(Boolean.FALSE, date.getAuto());
        date.setAuto(true);
        assertEquals(Boolean.TRUE, date.getAuto());
        date.setAuto(null);
        assertNull(date.getAuto());

        assertNull(date.getLabelOffset());
        date.setLabelOffset(200);
        assertEquals(200, date.getLabelOffset());
        date.setLabelOffset(null);
        assertNull(date.getLabelOffset());

        assertNull(date.getBaseTimeUnit());
        date.setBaseTimeUnit(TimeUnit.DAYS);
        assertEquals(TimeUnit.DAYS, date.getBaseTimeUnit());
        date.setBaseTimeUnit(null);
        assertNull(date.getBaseTimeUnit());

        assertNull(date.getMajorTimeUnit());
        date.setMajorTimeUnit(TimeUnit.MONTHS);
        assertEquals(TimeUnit.MONTHS, date.getMajorTimeUnit());
        assertNull(date.getMinorTimeUnit());
        date.setMinorTimeUnit(TimeUnit.YEARS);
        assertEquals(TimeUnit.YEARS, date.getMinorTimeUnit());

        XDDFSeriesAxis series = chart.createSeriesAxis(AxisPosition.BOTTOM);
        assertNull(series.getTickLabelSkip());
        series.setTickLabelSkip(2L);
        assertEquals(2L, series.getTickLabelSkip().longValue());
        assertNull(series.getTickMarkSkip());
        series.setTickMarkSkip(4L);
        assertEquals(4L, series.getTickMarkSkip().longValue());
    }

    @Test
    void testPlotAreaLayoutDataTableAndExtensionList() {
        XDDFChart chart = newXDDFChart();

        assertNull(chart.getLayout());
        XDDFLayout layout = chart.getOrCreateLayout();
        layout.getOrAddManualLayout().setX(0.1);
        assertEquals(0.1, chart.getLayout().getManualLayout().getX());
        chart.removeLayout();
        assertNull(chart.getLayout());

        assertNull(chart.getDataTable());
        XDDFDataTable table = chart.getOrCreateDataTable();
        table.setShowKeys(true);
        table.setShowHorizontalBorder(false);
        assertEquals(Boolean.TRUE, chart.getDataTable().getShowKeys());
        assertEquals(Boolean.FALSE, chart.getDataTable().getShowHorizontalBorder());
        chart.removeDataTable();
        assertNull(chart.getDataTable());

        assertNull(chart.getPlotAreaExtensionList());
        assertNotNull(chart.getOrCreatePlotAreaExtensionList());
        assertNotNull(chart.getPlotAreaExtensionList());
        chart.removePlotAreaExtensionList();
        assertNull(chart.getPlotAreaExtensionList());
    }

    @Test
    void testStockSeriesTrendlinesAndErrorBars() {
        XDDFChart chart = newXDDFChart();
        XDDFCategoryAxis category = chart.createCategoryAxis(AxisPosition.BOTTOM);
        XDDFValueAxis values = chart.createValueAxis(AxisPosition.LEFT);
        XDDFStockChartData stock = (XDDFStockChartData) chart.createData(ChartTypes.STOCK, category, values);
        XDDFStockChartData.Series series = (XDDFStockChartData.Series) stock.addSeries(
            XDDFDataSourcesFactory.fromArray(new String[]{"a", "b", "c"}),
            XDDFDataSourcesFactory.fromArray(new Double[]{1d, 2d, 3d}));

        assertTrue(series.getTrendlines().isEmpty());
        assertNotNull(series.addNewTrendline());
        assertEquals(1, series.getTrendlines().size());
        series.removeTrendline(0);
        assertTrue(series.getTrendlines().isEmpty());

        assertEquals(0, series.getErrorBarsCount());
        assertTrue(series.getErrorBarsList().isEmpty());
        assertNotNull(series.addNewErrorBars());
        assertEquals(1, series.getErrorBarsCount());
        assertNotNull(series.getErrorBars(0));
        assertEquals(1, series.getErrorBarsList().size());
        assertThrows(IndexOutOfBoundsException.class, () -> series.getErrorBars(1));
        series.removeErrorBars(0);
        assertEquals(0, series.getErrorBarsCount());
        assertFalse(series.hasErrorBars());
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
