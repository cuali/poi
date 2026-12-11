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

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.chart.*;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTChartLines;

@Beta
public class XDDFAreaChartData extends XDDFChartData {
    private CTAreaChart chart;

    @Internal
    protected XDDFAreaChartData(
            XDDFChart parent,
            CTAreaChart chart,
            Map<Long, XDDFChartAxis> categories,
            Map<Long, XDDFValueAxis> values) {
        super(parent);
        this.chart = chart;
        for (CTAreaSer series : chart.getSerArray()) {
            this.series.add(new Series(series, series.getCat(), series.getVal()));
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

    /**
     * @return the shape properties of the drop lines, creating them if necessary
     * @since 6.1.0
     */
    public XDDFShapeProperties getOrAddDropLines() {
        return getOrAddLinesProperties(chart.isSetDropLines() ? chart.getDropLines() : chart.addNewDropLines());
    }

    /**
     * @since 6.1.0
     */
    public void removeDropLines() {
        if (chart.isSetDropLines()) {
            chart.unsetDropLines();
        }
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


    public Grouping getGrouping() {
        if (chart.isSetGrouping()) {
            return Grouping.valueOf(chart.getGrouping().getVal());
        } else {
            return null;
        }
    }

    public void setGrouping(Grouping grouping) {
        if (grouping == null) {
            if (chart.isSetGrouping()) {
                chart.unsetGrouping();
            }
        } else {
            if (chart.isSetGrouping()) {
                chart.getGrouping().setVal(grouping.underlying);
            } else {
                chart.addNewGrouping().setVal(grouping.underlying);
            }
        }
    }

    @Override
    public XDDFChartData.Series addSeries(XDDFDataSource<?> category,
            XDDFNumericalDataSource<? extends Number> values) {
        final long index = this.parent.incrementSeriesCount();
        final CTAreaSer ctSer = this.chart.addNewSer();
        ctSer.addNewCat();
        ctSer.addNewVal();
        ctSer.addNewIdx().setVal(index);
        ctSer.addNewOrder().setVal(index);
        final Series added = new Series(ctSer, category, values);
        this.series.add(added);
        return added;
    }

    public class Series extends XDDFChartData.Series {
        private CTAreaSer series;

        protected Series(CTAreaSer series, XDDFDataSource<?> category,
                XDDFNumericalDataSource<? extends Number> values) {
            super(category, values);
            this.series = series;
        }

        protected Series(CTAreaSer series, CTAxDataSource category, CTNumDataSource values) {
            super(XDDFDataSourcesFactory.fromDataSource(category), XDDFDataSourcesFactory.fromDataSource(values));
            this.series = series;
        }

        /**
         * @since 5.2.3
         */
        public CTAreaSer getCTAreaSer() {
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
            return XDDFDataLabels.getOrCreate(series.isSetDLbls(), series::getDLbls, series::addNewDLbls, XDDFAreaChartData.this.parent);
        }

        /**
         * @return the trendlines of this series
         * @since 6.1.0
         */
        public List<XDDFTrendline> getTrendlines() {
            return XDDFTrendline.list(series.getTrendlineArray(), XDDFAreaChartData.this.parent);
        }

        /**
         * @return a new trendline added to this series
         * @since 6.1.0
         */
        public XDDFTrendline addNewTrendline() {
            return XDDFTrendline.of(series.addNewTrendline(), XDDFAreaChartData.this.parent);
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
         * @return the picture options, or null if unset
         * @since 6.1.0
         */
        public XDDFPictureOptions getPictureOptions() {
            return XDDFPictureOptions.of(series.getPictureOptions());
        }

        /**
         * @return the picture options, creating them if necessary
         * @since 6.1.0
         */
        public XDDFPictureOptions getOrCreatePictureOptions() {
            return XDDFPictureOptions.of(series.isSetPictureOptions()
                ? series.getPictureOptions()
                : series.addNewPictureOptions());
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
