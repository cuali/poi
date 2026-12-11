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
import java.util.List;
import java.util.Map;
import java.util.Collections;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDPt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTAxDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBubbleChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBubbleSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTSerTx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumData;

/**
 * @since 5.2.3
 */
@Beta
public class XDDFBubbleChartData extends XDDFChartData {
    private CTBubbleChart chart;

    public XDDFBubbleChartData(
            XDDFChart parent,
            CTBubbleChart chart,
            XDDFChartAxis category,
            XDDFValueAxis values) {
        super(parent);
        this.chart = chart;
        Map<Long, XDDFChartAxis> categories = null;
        Map<Long, XDDFValueAxis> mapValues = null;
        categories = Collections.singletonMap(category.getId(), category);
        mapValues = Collections.singletonMap(values.getId(), values);
        for (CTBubbleSer series : chart.getSerArray()) {
            this.series.add(new Series(series, series.getXVal(), series.getYVal()));
        }
        defineAxes(categories, mapValues);
    }

    @Internal
    protected XDDFBubbleChartData(
            XDDFChart parent,
            CTBubbleChart chart,
            Map<Long, XDDFChartAxis> categories,
            Map<Long, XDDFValueAxis> values) {
        super(parent);
        this.chart = chart;
        for (CTBubbleSer series : chart.getSerArray()) {
            this.series.add(new Series(series, series.getXVal(), series.getYVal()));
        }
        defineAxes(categories, values);
    }

    private void defineAxes(Map<Long, XDDFChartAxis> categories, Map<Long, XDDFValueAxis> values) {
        if (chart.sizeOfAxIdArray() == 0) {
            for (Long id : categories.keySet()) {
                chart.addNewAxId().setVal(id);
            }
            for (Long id : values.keySet()) {
                chart.addNewAxId().setVal(id);
            }
        }
        defineAxes(chart.getAxIdArray(), categories, values);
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
        } else {
            if (chart.isSetVaryColors()) {
                chart.getVaryColors().setVal(varyColors);
            } else {
                chart.addNewVaryColors().setVal(varyColors);
            }
        }
    }

    /**
     * @return the chart level data labels, creating them if necessary
     * @since 6.1.0
     */
    public XDDFDataLabels getOrCreateDataLabels() {
        return XDDFDataLabels.getOrCreate(chart.isSetDLbls(), chart::getDLbls, chart::addNewDLbls, parent);
    }


    /**
     * @return whether the bubbles are drawn with a 3D effect, or null if unset
     * @since 6.1.0
     */
    public Boolean getBubble3D() {
        return chart.isSetBubble3D() ? chart.getBubble3D().getVal() : null;
    }

    /**
     * @param bubble3D whether the bubbles are drawn with a 3D effect, or null to unset
     * @since 6.1.0
     */
    public void setBubble3D(Boolean bubble3D) {
        if (bubble3D == null) {
            if (chart.isSetBubble3D()) {
                chart.unsetBubble3D();
            }
        } else {
            (chart.isSetBubble3D() ? chart.getBubble3D() : chart.addNewBubble3D()).setVal(bubble3D);
        }
    }

    /**
     * @return the scale of the bubble sizes as percentage (0-300), or null if unset
     * @since 6.1.0
     */
    public Integer getBubbleScale() {
        if (!chart.isSetBubbleScale() || chart.getBubbleScale().xgetVal() == null) {
            return null;
        }
        String value = chart.getBubbleScale().xgetVal().getStringValue();
        return Integer.valueOf(value.endsWith("%") ? value.substring(0, value.length() - 1) : value);
    }

    /**
     * @param percent the scale of the bubble sizes as percentage (0-300), or null to unset
     * @since 6.1.0
     */
    public void setBubbleScale(Integer percent) {
        if (percent == null) {
            if (chart.isSetBubbleScale()) {
                chart.unsetBubbleScale();
            }
        } else if (percent < 0 || 300 < percent) {
            throw new IllegalArgumentException("Minimum inclusive: 0. Maximum inclusive: 300.");
        } else {
            (chart.isSetBubbleScale() ? chart.getBubbleScale() : chart.addNewBubbleScale())
                .setVal(percent + "%");
        }
    }

    /**
     * @return whether negative bubbles are shown, or null if unset
     * @since 6.1.0
     */
    public Boolean getShowNegativeBubbles() {
        return chart.isSetShowNegBubbles() ? chart.getShowNegBubbles().getVal() : null;
    }

    /**
     * @param show whether negative bubbles are shown, or null to unset
     * @since 6.1.0
     */
    public void setShowNegativeBubbles(Boolean show) {
        if (show == null) {
            if (chart.isSetShowNegBubbles()) {
                chart.unsetShowNegBubbles();
            }
        } else {
            (chart.isSetShowNegBubbles() ? chart.getShowNegBubbles() : chart.addNewShowNegBubbles()).setVal(show);
        }
    }

    /**
     * @return whether the bubble size represents the area or the width, or null if unset
     * @since 6.1.0
     */
    public SizeRepresents getSizeRepresents() {
        return chart.isSetSizeRepresents() && chart.getSizeRepresents().xgetVal() != null
            ? SizeRepresents.valueOf(chart.getSizeRepresents().getVal())
            : null;
    }

    /**
     * @param represents whether the bubble size represents the area or the width, or null to unset
     * @since 6.1.0
     */
    public void setSizeRepresents(SizeRepresents represents) {
        if (represents == null) {
            if (chart.isSetSizeRepresents()) {
                chart.unsetSizeRepresents();
            }
        } else {
            (chart.isSetSizeRepresents() ? chart.getSizeRepresents() : chart.addNewSizeRepresents())
                .setVal(represents.underlying);
        }
    }

    @Override
    public XDDFChartData.Series addSeries(XDDFDataSource<?> category,
                                          XDDFNumericalDataSource<? extends Number> values) {
        final long index = this.parent.incrementSeriesCount();
        final CTBubbleSer ctSer = this.chart.addNewSer();
        ctSer.addNewXVal();
        ctSer.addNewYVal();
        ctSer.addNewIdx().setVal(index);
        ctSer.addNewOrder().setVal(index);
        final Series added = new Series(ctSer, category, values);
        this.series.add(added);
        return added;
    }

    /**
     * Adds a series including its bubble sizes.
     *
     * @param category the x values
     * @param values the y values
     * @param bubbleSizes the bubble sizes
     * @return the added series
     * @since 6.1.0
     */
    public Series addSeries(XDDFDataSource<?> category,
                            XDDFNumericalDataSource<? extends Number> values,
                            XDDFNumericalDataSource<?> bubbleSizes) {
        Series added = (Series) addSeries(category, values);
        added.setBubbleSizes(bubbleSizes);
        return added;
    }

    public class Series extends XDDFChartData.Series {
        private CTBubbleSer series;

        protected Series(CTBubbleSer series, XDDFDataSource<?> category, XDDFNumericalDataSource<?> values) {
            super(category, values);
            this.series = series;
        }

        /**
         * @since 5.2.3
         */
        public CTBubbleSer getCTBubbleSer() {
            return series;
        }

        /**
         * @return the extension list of this series, or null if none is set
         * @since 6.1.0
         */
        public XDDFChartExtensionList getExtensionList() {
            return getExtLst(series.isSetExtLst(), series::getExtLst);
        }

        /**
         * @return the extension list of this series, creating it if necessary
         * @since 6.1.0
         */
        public XDDFChartExtensionList getOrCreateExtensionList() {
            return getOrCreateExtLst(series.isSetExtLst(), series::getExtLst, series::addNewExtLst);
        }

        /**
         * @param list the new extension list, or null to remove it
         * @since 6.1.0
         */
        public void setExtensionList(XDDFChartExtensionList list) {
            setExtLst(list, series.isSetExtLst(), series::getExtLst, series::addNewExtLst, series::unsetExtLst);
        }

        /**
         * Removes the extension list from this series.
         *
         * @since 6.1.0
         */
        public void removeExtensionList() {
            removeExtLst(series.isSetExtLst(), series::unsetExtLst);
        }

        protected Series(CTBubbleSer series, CTAxDataSource category, CTNumDataSource values) {
            super(XDDFDataSourcesFactory.fromDataSource(category), XDDFDataSourcesFactory.fromDataSource(values));
            this.series = series;
        }

        public void setBubbleSizes(XDDFNumericalDataSource<?> values) {
            if (series.isSetBubbleSize()) series.unsetBubbleSize();
            CTNumDataSource bubbleSizes = series.addNewBubbleSize();
            CTNumData cache = retrieveNumCache(bubbleSizes, values);
            values.fillNumericalCache(cache);
        }

        /**
         * @return the bubble sizes of this series, or null if unset
         * @since 6.1.0
         */
        public XDDFNumericalDataSource<? extends Number> getBubbleSizes() {
            return series.isSetBubbleSize() ? XDDFDataSourcesFactory.fromDataSource(series.getBubbleSize()) : null;
        }

        @Override
        protected CTSerTx getSeriesText() {
            if (series.isSetTx()) {
                return series.getTx();
            } else {
                return series.addNewTx();
            }
        }
        @Override
        public void setShowLeaderLines(boolean showLeaderLines) {
            getOrCreateDataLabels().setShowLeaderLines(showLeaderLines);
        }

        /**
         * @return the data labels of this series, creating them if necessary
         */
        public XDDFDataLabels getOrCreateDataLabels() {
            return XDDFDataLabels.getOrCreate(series.isSetDLbls(), series::getDLbls, series::addNewDLbls, XDDFBubbleChartData.this.parent);
        }

        /**
         * @return the trendlines of this series
         * @since 6.1.0
         */
        public List<XDDFTrendline> getTrendlines() {
            return XDDFTrendline.list(series.getTrendlineArray(), XDDFBubbleChartData.this.parent);
        }

        /**
         * @return a new trendline added to this series
         * @since 6.1.0
         */
        public XDDFTrendline addNewTrendline() {
            return XDDFTrendline.of(series.addNewTrendline(), XDDFBubbleChartData.this.parent);
        }

        /**
         * @param index the index of the trendline to remove
         * @since 6.1.0
         */
        public void removeTrendline(int index) {
            series.removeTrendline(index);
        }

        /**
         * @return the error bars of this series
         * @since 6.1.0
         */
        public List<XDDFErrorBars> getErrorBars() {
            return Arrays.stream(series.getErrBarsArray()).map(XDDFErrorBars::new).toList();
        }

        /**
         * @return the number of error bar definitions
         * @since 6.1.0
         */
        public int getErrorBarsCount() {
            return series.sizeOfErrBarsArray();
        }

        /**
         * @param index the index of the error bars
         * @return the error bars
         * @since 6.1.0
         */
        public XDDFErrorBars getErrorBars(int index) {
            return new XDDFErrorBars(series.getErrBarsArray(index));
        }

        /**
         * @return the error bars as a list
         * @since 6.1.0
         */
        public List<XDDFErrorBars> getErrorBarsList() {
            return getErrorBars();
        }

        /**
         * @return a new set of error bars added to this series
         * @since 6.1.0
         */
        public XDDFErrorBars addNewErrorBars() {
            return new XDDFErrorBars(series.addNewErrBars());
        }

        /**
         * @param index the position at which to insert the error bars
         * @return the inserted error bars
         * @since 6.1.0
         */
        public XDDFErrorBars insertNewErrorBars(int index) {
            return new XDDFErrorBars(series.insertNewErrBars(index));
        }

        /**
         * @param index the index of the error bars to remove
         * @since 6.1.0
         */
        public void removeErrorBars(int index) {
            series.removeErrBars(index);
        }

        /**
         * @return whether this series is drawn with a 3D effect, or null if unset
         */
        public Boolean getBubble3D() {
            return series.isSetBubble3D() ? series.getBubble3D().getVal() : null;
        }

        /**
         * @param bubble3D whether this series is drawn with a 3D effect, or null to unset
         */
        public void setBubble3D(Boolean bubble3D) {
            if (bubble3D == null) {
                if (series.isSetBubble3D()) {
                    series.unsetBubble3D();
                }
            } else {
                (series.isSetBubble3D() ? series.getBubble3D() : series.addNewBubble3D()).setVal(bubble3D);
            }
        }

        /**
         * @return whether the bubbles are inverted for negative values, or null if unset
         * @since 6.1.0
         */
        public Boolean getInvertIfNegative() {
            return series.isSetInvertIfNegative() ? series.getInvertIfNegative().getVal() : null;
        }

        /**
         * @param invertIfNegative whether the bubbles are inverted for negative
         *            values, or null to unset
         * @since 6.1.0
         */
        public void setInvertIfNegative(Boolean invertIfNegative) {
            if (invertIfNegative == null) {
                if (series.isSetInvertIfNegative()) {
                    series.unsetInvertIfNegative();
                }
            } else {
                (series.isSetInvertIfNegative()
                    ? series.getInvertIfNegative()
                    : series.addNewInvertIfNegative()).setVal(invertIfNegative);
            }
        }

        @Override
        public XDDFShapeProperties getShapeProperties() {
            return getSpPr(series.isSetSpPr(), series::getSpPr);
        }

        @Override
        public void setShapeProperties(XDDFShapeProperties properties) {
            setSpPr(properties, series.isSetSpPr(), series::getSpPr, series::addNewSpPr, series::unsetSpPr);
        }

        @Override
        protected CTAxDataSource getAxDS() {
            return series.getXVal();
        }

        @Override
        protected CTNumDataSource getNumDS() {
            return series.getYVal();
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
