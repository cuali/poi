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
     */
    public XDDFDataLabels getOrCreateDataLabels() {
        return XDDFDataLabels.of(chart.isSetDLbls() ? chart.getDLbls() : chart.addNewDLbls());
    }


    /**
     * @return whether the bubbles are drawn with a 3D effect, or null if unset
     */
    public Boolean getBubble3D() {
        return chart.isSetBubble3D() ? chart.getBubble3D().getVal() : null;
    }

    /**
     * @param bubble3D whether the bubbles are drawn with a 3D effect, or null to unset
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
     */
    public Boolean getShowNegativeBubbles() {
        return chart.isSetShowNegBubbles() ? chart.getShowNegBubbles().getVal() : null;
    }

    /**
     * @param show whether negative bubbles are shown, or null to unset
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
     */
    public SizeRepresents getSizeRepresents() {
        return chart.isSetSizeRepresents() && chart.getSizeRepresents().xgetVal() != null
            ? SizeRepresents.valueOf(chart.getSizeRepresents().getVal())
            : null;
    }

    /**
     * @param represents whether the bubble size represents the area or the width, or null to unset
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
            return XDDFDataLabels.of(series.isSetDLbls() ? series.getDLbls() : series.addNewDLbls());
        }

        /**
         * @return the trendlines of this series
         */
        public List<XDDFTrendline> getTrendlines() {
            return Arrays.stream(series.getTrendlineArray()).map(XDDFTrendline::of).toList();
        }

        /**
         * @return a new trendline added to this series
         */
        public XDDFTrendline addNewTrendline() {
            return XDDFTrendline.of(series.addNewTrendline());
        }

        /**
         * @param index the index of the trendline to remove
         */
        public void removeTrendline(int index) {
            series.removeTrendline(index);
        }

        /**
         * @return the error bars of this series
         */
        public List<XDDFErrorBars> getErrorBars() {
            return Arrays.stream(series.getErrBarsArray()).map(XDDFErrorBars::new).toList();
        }

        /**
         * @return a new set of error bars added to this series
         */
        public XDDFErrorBars addNewErrorBars() {
            return new XDDFErrorBars(series.addNewErrBars());
        }

        /**
         * @param index the index of the error bars to remove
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

        @Override
        public XDDFShapeProperties getShapeProperties() {
            if (series.isSetSpPr()) {
                return new XDDFShapeProperties(series.getSpPr());
            } else {
                return null;
            }
        }

        @Override
        public void setShapeProperties(XDDFShapeProperties properties) {
            if (properties == null) {
                if (series.isSetSpPr()) {
                    series.unsetSpPr();
                }
            } else {
                if (series.isSetSpPr()) {
                    series.setSpPr(properties.getXmlObject());
                } else {
                    series.addNewSpPr().set(properties.getXmlObject());
                }
            }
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
