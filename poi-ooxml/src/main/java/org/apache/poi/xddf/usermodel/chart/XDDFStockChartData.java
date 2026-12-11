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

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTAxDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDPt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTLineSer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTMarker;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTSerTx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTStockChart;

/**
 * A stock chart (high-low-close or open-high-low-close).
 *
 * @since 6.1.0
 */
@Beta
public class XDDFStockChartData extends XDDFChartData {
    private final CTStockChart chart;

    @Internal
    protected XDDFStockChartData(XDDFChart parent, CTStockChart chart,
            java.util.Map<Long, XDDFChartAxis> categories, java.util.Map<Long, XDDFValueAxis> values) {
        super(parent);
        this.chart = chart;
        for (CTLineSer series : chart.getSerArray()) {
            this.series.add(new Series(series, series.getCat(), series.getVal()));
        }
        defineAxes(categories, values);
    }

    private void defineAxes(java.util.Map<Long, XDDFChartAxis> categories,
            java.util.Map<Long, XDDFValueAxis> values) {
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
        // stock charts have no varyColors element
    }

    /**
     * @return the chart level data labels, creating them if necessary
     */
    public XDDFDataLabels getOrCreateDataLabels() {
        return XDDFDataLabels.of(chart.isSetDLbls() ? chart.getDLbls() : chart.addNewDLbls(), parent);
    }


    @Override
    public XDDFChartData.Series addSeries(XDDFDataSource<?> category,
            XDDFNumericalDataSource<? extends Number> values) {
        final long index = this.parent.incrementSeriesCount();
        final CTLineSer ctSer = this.chart.addNewSer();
        ctSer.addNewCat();
        ctSer.addNewVal();
        ctSer.addNewIdx().setVal(index);
        ctSer.addNewOrder().setVal(index);
        final Series added = new Series(ctSer, category, values);
        this.series.add(added);
        return added;
    }

    public XDDFShapeProperties getOrAddDropLines() {
        return getOrAddLinesProperties(chart.isSetDropLines() ? chart.getDropLines() : chart.addNewDropLines());
    }

    public void removeDropLines() {
        if (chart.isSetDropLines()) {
            chart.unsetDropLines();
        }
    }

    public XDDFShapeProperties getOrAddHiLowLines() {
        return getOrAddLinesProperties(chart.isSetHiLowLines() ? chart.getHiLowLines() : chart.addNewHiLowLines());
    }

    public void removeHiLowLines() {
        if (chart.isSetHiLowLines()) {
            chart.unsetHiLowLines();
        }
    }

    public XDDFUpDownBars getOrAddUpDownBars() {
        return XDDFUpDownBars.of(chart.isSetUpDownBars() ? chart.getUpDownBars() : chart.addNewUpDownBars());
    }

    public void removeUpDownBars() {
        if (chart.isSetUpDownBars()) {
            chart.unsetUpDownBars();
        }
    }

    public class Series extends XDDFChartData.Series {
        private final CTLineSer series;

        protected Series(CTLineSer series, XDDFDataSource<?> category,
                XDDFNumericalDataSource<? extends Number> values) {
            super(category, values);
            this.series = series;
        }

        protected Series(CTLineSer series, CTAxDataSource category, CTNumDataSource values) {
            super(XDDFDataSourcesFactory.fromDataSource(category), XDDFDataSourcesFactory.fromDataSource(values));
            this.series = series;
        }

        public CTLineSer getCTLineSer() {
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
            return XDDFDataLabels.of(series.isSetDLbls() ? series.getDLbls() : series.addNewDLbls(), XDDFStockChartData.this.parent);
        }

        /**
         * @return the trendlines of this series
         */
        public List<XDDFTrendline> getTrendlines() {
            return Arrays.stream(series.getTrendlineArray()).map(t -> XDDFTrendline.of(t, XDDFStockChartData.this.parent)).toList();
        }

        /**
         * @return a new trendline added to this series
         */
        public XDDFTrendline addNewTrendline() {
            return XDDFTrendline.of(series.addNewTrendline(), XDDFStockChartData.this.parent);
        }

        /**
         * @param index the index of the trendline to remove
         */
        public void removeTrendline(int index) {
            series.removeTrendline(index);
        }

        /**
         * @return the number of error bar definitions (0 or 1)
         */
        public int getErrorBarsCount() {
            return series.isSetErrBars() ? 1 : 0;
        }

        /**
         * @param index must be 0
         * @return the error bars
         */
        public XDDFErrorBars getErrorBars(int index) {
            if (index != 0 || !series.isSetErrBars()) {
                throw new IndexOutOfBoundsException("Only one error bar definition is supported");
            }
            return new XDDFErrorBars(series.getErrBars());
        }

        /**
         * @return the error bars as a list of at most one element
         */
        public List<XDDFErrorBars> getErrorBarsList() {
            return series.isSetErrBars()
                ? Arrays.asList(new XDDFErrorBars(series.getErrBars()))
                : Arrays.asList();
        }

        /**
         * Adds error bars, replacing an existing definition because this chart
         * type supports only one.
         *
         * @return the new error bars
         */
        public XDDFErrorBars addNewErrorBars() {
            if (series.isSetErrBars()) {
                series.unsetErrBars();
            }
            return new XDDFErrorBars(series.addNewErrBars());
        }

        /**
         * @param index must be 0
         */
        public void removeErrorBars(int index) {
            if (index != 0 || !series.isSetErrBars()) {
                throw new IndexOutOfBoundsException("Only one error bar definition is supported");
            }
            series.unsetErrBars();
        }

        /**
         * @return true if error bars are defined
         */
        public boolean hasErrorBars() {
            return series.isSetErrBars();
        }

        /**
         * @return the error bars, or null if unset
         */
        public XDDFErrorBars getErrorBars() {
            return series.isSetErrBars() ? new XDDFErrorBars(series.getErrBars()) : null;
        }

        /**
         * @param bars the error bars, or null to remove them
         */
        public void setErrorBars(XDDFErrorBars bars) {
            if (bars == null) {
                if (series.isSetErrBars()) {
                    series.unsetErrBars();
                }
            } else if (series.isSetErrBars()) {
                series.getErrBars().set(bars.getXmlObject());
            } else {
                series.addNewErrBars().set(bars.getXmlObject());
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

        public Boolean isSmooth() {
            return series.isSetSmooth() ? series.getSmooth().getVal() : null;
        }

        public void setSmooth(Boolean smooth) {
            if (smooth == null) {
                if (series.isSetSmooth()) {
                    series.unsetSmooth();
                }
            } else {
                (series.isSetSmooth() ? series.getSmooth() : series.addNewSmooth()).setVal(smooth);
            }
        }

        public MarkerStyle getMarkerStyle() {
            CTMarker marker = series.isSetMarker() ? series.getMarker() : null;
            return marker != null && marker.isSetSymbol() ? MarkerStyle.valueOf(marker.getSymbol().getVal()) : null;
        }

        public void setMarkerStyle(MarkerStyle style) {
            CTMarker marker = getMarker();
            (marker.isSetSymbol() ? marker.getSymbol() : marker.addNewSymbol()).setVal(style.underlying);
        }

        public Short getMarkerSize() {
            CTMarker marker = series.isSetMarker() ? series.getMarker() : null;
            return marker != null && marker.isSetSize() ? marker.getSize().getVal() : null;
        }

        public void setMarkerSize(short size) {
            if (size < 2 || 72 < size) {
                throw new IllegalArgumentException("Minimum inclusive: 2; Maximum inclusive: 72");
            }
            CTMarker marker = getMarker();
            (marker.isSetSize() ? marker.getSize() : marker.addNewSize()).setVal(size);
        }

        public XDDFShapeProperties getMarkerShapeProperties() {
            CTMarker marker = series.isSetMarker() ? series.getMarker() : null;
            return marker != null && marker.isSetSpPr() ? new XDDFShapeProperties(marker.getSpPr()) : null;
        }

        public XDDFShapeProperties getOrCreateMarkerShapeProperties() {
            CTMarker marker = getMarker();
            return new XDDFShapeProperties(marker.isSetSpPr() ? marker.getSpPr() : marker.addNewSpPr());
        }

        private CTMarker getMarker() {
            return series.isSetMarker() ? series.getMarker() : series.addNewMarker();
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
