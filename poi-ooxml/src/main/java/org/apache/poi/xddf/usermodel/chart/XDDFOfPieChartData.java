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

import java.util.Arrays;
import java.util.Collections;
import java.util.List;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.xmlbeans.XmlAnySimpleType;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTAxDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTCustSplit;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTChartLines;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDPt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTOfPieChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPieSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTSerTx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTUnsignedInt;

/**
 * An OfPie chart, a pie chart with a secondary bar or pie for the small slices.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFOfPieChartData extends XDDFChartData {
    private final CTOfPieChart chart;

    @Internal
    protected XDDFOfPieChartData(XDDFChart parent, CTOfPieChart chart) {
        super(parent);
        this.chart = chart;
        for (CTPieSer series : chart.getSerArray()) {
            this.series.add(new Series(series, series.getCat(), series.getVal()));
        }
    }

    @Internal
    @Override
    protected void removeCTSeries(int n) {
        chart.removeSer(n);
    }

    @Override
    public void setVaryColors(Boolean varyColors) {
        if (varyColors == null) {
            if (chart.isSetVaryColors()) {
                chart.unsetVaryColors();
            }
        } else if (chart.isSetVaryColors()) {
            chart.getVaryColors().setVal(varyColors);
        } else {
            chart.addNewVaryColors().setVal(varyColors);
        }
    }

    /**
     * @return the chart level data labels, creating them if necessary
     */
    public XDDFDataLabels getOrCreateDataLabels() {
        return XDDFDataLabels.getOrCreate(chart.isSetDLbls(), chart::getDLbls, chart::addNewDLbls, parent);
    }


    public OfPieType getOfPieType() {
        return chart.getOfPieType() == null || chart.getOfPieType().xgetVal() == null
            ? null
            : OfPieType.valueOf(chart.getOfPieType().getVal());
    }

    public void setOfPieType(OfPieType type) {
        if (type == null) {
            throw new IllegalArgumentException("type must not be null");
        }
        (chart.getOfPieType() == null ? chart.addNewOfPieType() : chart.getOfPieType())
            .setVal(type.underlying);
    }

    /**
     * @return the gap width as percentage (0-500), or null if unset
     */
    public Integer getGapWidth() {
        return chart.isSetGapWidth() ? parsePercentOrInt(chart.getGapWidth().xgetVal()) : null;
    }

    /**
     * @param percent the gap width as percentage (0-500), or null to unset
     */
    public void setGapWidth(Integer percent) {
        if (percent == null) {
            if (chart.isSetGapWidth()) {
                chart.unsetGapWidth();
            }
        } else if (percent < 0 || 500 < percent) {
            throw new IllegalArgumentException("Minimum inclusive: 0. Maximum inclusive: 500.");
        } else {
            (chart.isSetGapWidth() ? chart.getGapWidth() : chart.addNewGapWidth()).setVal(percent + "%");
        }
    }

    public SplitType getSplitType() {
        return chart.isSetSplitType() && chart.getSplitType().xgetVal() != null
            ? SplitType.valueOf(chart.getSplitType().getVal())
            : null;
    }

    public void setSplitType(SplitType type) {
        if (type == null) {
            if (chart.isSetSplitType()) {
                chart.unsetSplitType();
            }
        } else {
            (chart.isSetSplitType() ? chart.getSplitType() : chart.addNewSplitType()).setVal(type.underlying);
        }
    }

    public Double getSplitPosition() {
        return chart.isSetSplitPos() ? chart.getSplitPos().getVal() : null;
    }

    public void setSplitPosition(Double position) {
        if (position == null) {
            if (chart.isSetSplitPos()) {
                chart.unsetSplitPos();
            }
        } else {
            (chart.isSetSplitPos() ? chart.getSplitPos() : chart.addNewSplitPos()).setVal(position);
        }
    }

    /**
     * @return the size of the second pie or bar as percentage (5-200), or null if unset
     */
    public Integer getSecondPieSize() {
        return chart.isSetSecondPieSize() ? parsePercentOrInt(chart.getSecondPieSize().xgetVal()) : null;
    }

    /**
     * @param percent the size of the second pie or bar as percentage (5-200), or null to unset
     */
    public void setSecondPieSize(Integer percent) {
        if (percent == null) {
            if (chart.isSetSecondPieSize()) {
                chart.unsetSecondPieSize();
            }
        } else if (percent < 5 || 200 < percent) {
            throw new IllegalArgumentException("Minimum inclusive: 5. Maximum inclusive: 200.");
        } else {
            (chart.isSetSecondPieSize() ? chart.getSecondPieSize() : chart.addNewSecondPieSize())
                .setVal(percent + "%");
        }
    }

    /**
     * @return the data point indices which are moved to the second pie, an empty list if unset
     */
    public List<Long> getCustomSplitPoints() {
        if (!chart.isSetCustSplit()) {
            return Collections.emptyList();
        }
        return Arrays.stream(chart.getCustSplit().getSecondPiePtArray())
            .map(CTUnsignedInt::getVal)
            .toList();
    }

    /**
     * Adds a data point index to the second pie. The split type is set to
     * {@link SplitType#CUSTOM}, if it isn't set yet.
     *
     * @param index the data point index
     */
    public void addCustomSplitPoint(long index) {
        CTCustSplit split = chart.isSetCustSplit() ? chart.getCustSplit() : chart.addNewCustSplit();
        split.addNewSecondPiePt().setVal(index);
        if (getSplitType() == null) {
            setSplitType(SplitType.CUSTOM);
        }
    }

    /**
     * @param index the position in the custom split point list to remove
     */
    public void removeCustomSplitPoint(int index) {
        if (chart.isSetCustSplit()) {
            chart.getCustSplit().removeSecondPiePt(index);
        }
    }

    /**
     * Replaces the data point indices which are moved to the second pie. The
     * split type is set to {@link SplitType#CUSTOM}, if it isn't set yet.
     *
     * @param points the data point indices, or null to remove the custom split
     */
    public void setCustomSplitPoints(List<Long> points) {
        if (points == null) {
            if (chart.isSetCustSplit()) {
                chart.unsetCustSplit();
            }
            return;
        }
        CTCustSplit split = chart.isSetCustSplit() ? chart.getCustSplit() : chart.addNewCustSplit();
        for (int i = split.sizeOfSecondPiePtArray() - 1; i >= 0; i--) {
            split.removeSecondPiePt(i);
        }
        for (Long point : points) {
            split.addNewSecondPiePt().setVal(point);
        }
        if (getSplitType() == null) {
            setSplitType(SplitType.CUSTOM);
        }
    }

    /**
     * @return the shape properties of the series lines, creating them if necessary
     */
    public XDDFShapeProperties getOrAddSeriesLines() {
        CTChartLines lines = chart.sizeOfSerLinesArray() == 0
            ? chart.addNewSerLines()
            : chart.getSerLinesArray(0);
        return getOrAddLinesProperties(lines);
    }

    public void removeSeriesLines() {
        if (chart.sizeOfSerLinesArray() > 0) {
            chart.removeSerLines(0);
        }
    }

    private static Integer parsePercentOrInt(XmlAnySimpleType value) {
        if (value == null) {
            return null;
        }
        String s = value.getStringValue();
        return Integer.valueOf(s.endsWith("%") ? s.substring(0, s.length() - 1) : s);
    }

    @Override
    public XDDFChartData.Series addSeries(XDDFDataSource<?> category,
            XDDFNumericalDataSource<? extends Number> values) {
        final long index = this.parent.incrementSeriesCount();
        final CTPieSer ctSer = this.chart.addNewSer();
        ctSer.addNewCat();
        ctSer.addNewVal();
        ctSer.addNewIdx().setVal(index);
        ctSer.addNewOrder().setVal(index);
        final Series added = new Series(ctSer, category, values);
        this.series.add(added);
        return added;
    }

    public class Series extends XDDFChartData.Series {
        private final CTPieSer series;

        protected Series(CTPieSer series, XDDFDataSource<?> category,
                XDDFNumericalDataSource<? extends Number> values) {
            super(category, values);
            this.series = series;
        }

        protected Series(CTPieSer series, CTAxDataSource category, CTNumDataSource values) {
            super(XDDFDataSourcesFactory.fromDataSource(category), XDDFDataSourcesFactory.fromDataSource(values));
            this.series = series;
        }

        public CTPieSer getCTPieSer() {
            return series;
        }

        /**
         * @return the extension list of this series, or null if none is set
         */
        public XDDFChartExtensionList getExtensionList() {
            return getExtLst(series.isSetExtLst(), series::getExtLst);
        }

        /**
         * @return the extension list of this series, creating it if necessary
         */
        public XDDFChartExtensionList getOrCreateExtensionList() {
            return getOrCreateExtLst(series.isSetExtLst(), series::getExtLst, series::addNewExtLst);
        }

        /**
         * @param list the new extension list, or null to remove it
         */
        public void setExtensionList(XDDFChartExtensionList list) {
            setExtLst(list, series.isSetExtLst(), series::getExtLst, series::addNewExtLst, series::unsetExtLst);
        }

        /**
         * Removes the extension list from this series.
         */
        public void removeExtensionList() {
            removeExtLst(series.isSetExtLst(), series::unsetExtLst);
        }

        @Override
        protected CTSerTx getSeriesText() {
            return series.isSetTx() ? series.getTx() : series.addNewTx();
        }

        @Override
        public void setShowLeaderLines(boolean showLeaderLines) {
            getOrCreateDataLabels().setShowLeaderLines(showLeaderLines);
        }

        /**
         * @return the data labels of this series, creating them if necessary
         */
        public XDDFDataLabels getOrCreateDataLabels() {
            return XDDFDataLabels.getOrCreate(series.isSetDLbls(), series::getDLbls, series::addNewDLbls, XDDFOfPieChartData.this.parent);
        }

        @Override
        public XDDFShapeProperties getShapeProperties() {
            return getSpPr(series.isSetSpPr(), series::getSpPr);
        }

        @Override
        public void setShapeProperties(XDDFShapeProperties properties) {
            setSpPr(properties, series.isSetSpPr(), series::getSpPr, series::addNewSpPr, series::unsetSpPr);
        }

        public Long getExplosion() {
            return series.isSetExplosion() ? series.getExplosion().getVal() : null;
        }

        public void setExplosion(Long explosion) {
            if (explosion == null) {
                if (series.isSetExplosion()) {
                    series.unsetExplosion();
                }
            } else {
                (series.isSetExplosion() ? series.getExplosion() : series.addNewExplosion()).setVal(explosion);
            }
        }

        @Override
        protected CTAxDataSource getAxDS() {
            return series.getCat();
        }

        @Override
        protected CTNumDataSource getNumDS() {
            return series.getVal();
        }

        @Override
        protected void setIndex(long val) {
            series.getIdx().setVal(val);
        }

        @Override
        protected void setOrder(long val) {
            series.getOrder().setVal(val);
        }

        @Override
        protected List<CTDPt> getDPtList() {
            return series.getDPtList();
        }
    }
}
