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
public class XDDFLineChartData extends XDDFChartData {
    private CTLineChart chart;

    @Internal
    protected XDDFLineChartData(
            XDDFChart parent,
            CTLineChart chart,
            Map<Long, XDDFChartAxis> categories,
            Map<Long, XDDFValueAxis> values) {
        super(parent);
        this.chart = chart;
        for (CTLineSer series : chart.getSerArray()) {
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

    /**
     * @return the shape properties of the high/low lines, creating them if necessary
     * @since 6.1.0
     */
    public XDDFShapeProperties getOrAddHiLowLines() {
        return getOrAddLinesProperties(chart.isSetHiLowLines() ? chart.getHiLowLines() : chart.addNewHiLowLines());
    }

    /**
     * @since 6.1.0
     */
    public void removeHiLowLines() {
        if (chart.isSetHiLowLines()) {
            chart.unsetHiLowLines();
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
        return Grouping.valueOf(chart.getGrouping().getVal());
    }

   public void setGrouping(Grouping grouping) {
      if (chart.getGrouping() != null) {
         chart.getGrouping().setVal(grouping.underlying);
      } else {
         chart.addNewGrouping().setVal(grouping.underlying);
      }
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

    public class Series extends XDDFChartData.Series {
        private CTLineSer series;

        protected Series(CTLineSer series, XDDFDataSource<?> category,
                XDDFNumericalDataSource<? extends Number> values) {
            super(category, values);
            this.series = series;
        }

        protected Series(CTLineSer series, CTAxDataSource category, CTNumDataSource values) {
            super(XDDFDataSourcesFactory.fromDataSource(category), XDDFDataSourcesFactory.fromDataSource(values));
            this.series = series;
        }

        /**
         * @since 5.2.3
         */
        public CTLineSer getCTLineSer() {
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
            return XDDFDataLabels.getOrCreate(series.isSetDLbls(), series::getDLbls, series::addNewDLbls, XDDFLineChartData.this.parent);
        }

        /**
         * @return the trendlines of this series
         * @since 6.1.0
         */
        public List<XDDFTrendline> getTrendlines() {
            return XDDFTrendline.list(series.getTrendlineArray(), XDDFLineChartData.this.parent);
        }

        /**
         * @return a new trendline added to this series
         * @since 6.1.0
         */
        public XDDFTrendline addNewTrendline() {
            return XDDFTrendline.of(series.addNewTrendline(), XDDFLineChartData.this.parent);
        }

        /**
         * @param index the index of the trendline to remove
         * @since 6.1.0
         */
        public void removeTrendline(int index) {
            series.removeTrendline(index);
        }

        @Override
        public XDDFShapeProperties getShapeProperties() {
            return getSpPr(series.isSetSpPr(), series::getSpPr);
        }

        @Override
        public void setShapeProperties(XDDFShapeProperties properties) {
            setSpPr(properties, series.isSetSpPr(), series::getSpPr, series::addNewSpPr, series::unsetSpPr);
        }

        /**
         * @since 4.0.1
         */
        public Boolean isSmooth() {
            if (series.isSetSmooth()) {
                return series.getSmooth().getVal();
            } else {
                return false;
            }
        }

        /**
         * @param smooth
         *        whether or not to smooth lines, if <code>null</code> then reverts to default.
         * @since 4.0.1
         */
        public void setSmooth(Boolean smooth) {
            if (smooth == null) {
                if (series.isSetSmooth()) {
                    series.unsetSmooth();
                }
            } else {
                if (series.isSetSmooth()) {
                    series.getSmooth().setVal(smooth);
                } else {
                    series.addNewSmooth().setVal(smooth);
                }
            }
        }

        /**
         * @param size
         * <dl><dt>Minimum inclusive:</dt><dd>2</dd><dt>Maximum inclusive:</dt><dd>72</dd></dl>
         */
        public void setMarkerSize(short size) {
            if (size < 2 || 72 < size) {
                throw new IllegalArgumentException("Minimum inclusive: 2; Maximum inclusive: 72");
            }
            CTMarker marker = getMarker();
            if (marker.isSetSize()) {
                marker.getSize().setVal(size);
            } else {
                marker.addNewSize().setVal(size);
            }
        }

        public void setMarkerStyle(MarkerStyle style) {
            CTMarker marker = getMarker();
            if (marker.isSetSymbol()) {
                marker.getSymbol().setVal(style.underlying);
            } else {
                marker.addNewSymbol().setVal(style.underlying);
            }
        }

        /**
         * @return the marker style, or null if unset
         * @since 6.1.0
         */
        public MarkerStyle getMarkerStyle() {
            CTMarker marker = series.isSetMarker() ? series.getMarker() : null;
            return marker != null && marker.isSetSymbol() ? MarkerStyle.valueOf(marker.getSymbol().getVal()) : null;
        }

        /**
         * @return the marker size, or null if unset
         * @since 6.1.0
         */
        public Short getMarkerSize() {
            CTMarker marker = series.isSetMarker() ? series.getMarker() : null;
            return marker != null && marker.isSetSize() ? marker.getSize().getVal() : null;
        }

        /**
         * @return the marker shape properties, or null if unset
         * @since 6.1.0
         */
        public XDDFShapeProperties getMarkerShapeProperties() {
            CTMarker marker = series.isSetMarker() ? series.getMarker() : null;
            return marker != null && marker.isSetSpPr() ? new XDDFShapeProperties(marker.getSpPr()) : null;
        }

        /**
         * @return the marker shape properties, creating them if necessary
         * @since 6.1.0
         */
        public XDDFShapeProperties getOrCreateMarkerShapeProperties() {
            CTMarker marker = getMarker();
            return new XDDFShapeProperties(marker.isSetSpPr() ? marker.getSpPr() : marker.addNewSpPr());
        }

        private CTMarker getMarker() {
            if (series.isSetMarker()) {
                return series.getMarker();
            } else {
                return series.addNewMarker();
            }
        }

        /**
         * @since 4.1.2
         */
        public boolean hasErrorBars() {
            return series.isSetErrBars();
        }

        /**
         * @since 6.1.0
         */
        public XDDFErrorBars getErrorBars() {
                if (series.isSetErrBars()) {
                    return new XDDFErrorBars(series.getErrBars());
                } else {
                    return null;
                }
        }

        /**
         * @since 4.1.2
         */
        public void setErrorBars(XDDFErrorBars bars) {
            if (bars == null) {
                if (series.isSetErrBars()) {
                    series.unsetErrBars();
                }
            } else {
                if (series.isSetErrBars()) {
                    series.getErrBars().set(bars.getXmlObject());
                } else {
                    series.addNewErrBars().set(bars.getXmlObject());
                }
            }
        }

        /**
         * @return the number of error bar definitions (0 or 1)
         * @since 6.1.0
         */
        public int getErrorBarsCount() {
            return series.isSetErrBars() ? 1 : 0;
        }

        /**
         * @param index must be 0
         * @return the error bars
         * @since 6.1.0
         */
        public XDDFErrorBars getErrorBars(int index) {
            if (index != 0 || !series.isSetErrBars()) {
                throw new IndexOutOfBoundsException("Only one error bar definition is supported");
            }
            return new XDDFErrorBars(series.getErrBars());
        }

        /**
         * @return the error bars as a list of at most one element
         * @since 6.1.0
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
         * @since 6.1.0
         */
        public XDDFErrorBars addNewErrorBars() {
            if (series.isSetErrBars()) {
                series.unsetErrBars();
            }
            return new XDDFErrorBars(series.addNewErrBars());
        }

        /**
         * @param index must be 0
         * @since 6.1.0
         */
        public void removeErrorBars(int index) {
            if (index != 0 || !series.isSetErrBars()) {
                throw new IndexOutOfBoundsException("Only one error bar definition is supported");
            }
            series.unsetErrBars();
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
