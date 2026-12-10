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
        return XDDFDataLabels.of(chart.isSetDLbls() ? chart.getDLbls() : chart.addNewDLbls());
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
            return XDDFDataLabels.of(series.isSetDLbls() ? series.getDLbls() : series.addNewDLbls());
        }

        @Override
        public XDDFShapeProperties getShapeProperties() {
            return series.isSetSpPr() ? new XDDFShapeProperties(series.getSpPr()) : null;
        }

        @Override
        public void setShapeProperties(XDDFShapeProperties properties) {
            if (properties == null) {
                if (series.isSetSpPr()) {
                    series.unsetSpPr();
                }
            } else if (series.isSetSpPr()) {
                series.setSpPr(properties.getXmlObject());
            } else {
                series.addNewSpPr().set(properties.getXmlObject());
            }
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
