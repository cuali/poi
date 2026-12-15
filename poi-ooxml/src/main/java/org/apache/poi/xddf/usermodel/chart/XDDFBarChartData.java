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

import org.apache.poi.ooxml.util.POIXMLUnits;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.util.MathUtil;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.chart.*;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTChartLines;

@Beta
public class XDDFBarChartData extends XDDFChartData {
    private CTBarChart chart;

    @Internal
    protected XDDFBarChartData(
            XDDFChart parent,
            CTBarChart chart,
            Map<Long, XDDFChartAxis> categories,
            Map<Long, XDDFValueAxis> values) {
        super(parent);
        this.chart = chart;
        if (chart.getBarDir() == null) {
            chart.addNewBarDir().setVal(BarDirection.BAR.underlying);
        }
        for (CTBarSer series : chart.getSerArray()) {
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
     * @return the shape properties of the series lines, creating them if necessary
     * @since 6.1.0
     */
    public XDDFShapeProperties getOrAddSeriesLines() {
        CTChartLines lines = chart.sizeOfSerLinesArray() == 0
            ? chart.addNewSerLines()
            : chart.getSerLinesArray(0);
        return getOrAddLinesProperties(lines);
    }

    /**
     * @return the number of series lines elements
     * @since 6.1.0
     */
    public int getSeriesLinesCount() {
        return chart.sizeOfSerLinesArray();
    }

    /**
     * @param index the index of the series lines to remove
     * @since 6.1.0
     */
    public void removeSeriesLines(int index) {
        chart.removeSerLines(index);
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


    public BarDirection getBarDirection() {
        return BarDirection.valueOf(chart.getBarDir().getVal());
    }

    public void setBarDirection(BarDirection direction) {
        chart.getBarDir().setVal(direction.underlying);
    }

    public BarGrouping getBarGrouping() {
        if (chart.isSetGrouping()) {
            return BarGrouping.valueOf(chart.getGrouping().getVal());
        } else {
            return null;
        }
    }

    public void setBarGrouping(BarGrouping grouping) {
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

    public Integer getGapWidth() {
        return (chart.isSetGapWidth()) ? MathUtil.safeDoubleToInt(POIXMLUnits.parsePercent(chart.getGapWidth().xgetVal()) / 1000.) : null;
    }

    public void setGapWidth(Integer width) {
        if (width == null) {
            if (chart.isSetGapWidth()) {
                chart.unsetGapWidth();
            }
        } else {
            if (chart.isSetGapWidth()) {
                chart.getGapWidth().setVal(width);
            } else {
                chart.addNewGapWidth().setVal(width);
            }
        }
    }

    public Byte getOverlap() {
        return chart.isSetOverlap() ? (byte)(POIXMLUnits.parsePercent(chart.getOverlap().xgetVal())/1000) : null;
    }

    /**
     * @param overlap
     *            <dl>
     *            <dt>Minimum inclusive =</dt>
     *            <dd>-100</dd>
     *            <dt>Maximum inclusive =</dt>
     *            <dd>100</dd>
     *            </dl>
     */
    public void setOverlap(Byte overlap) {
        if (overlap == null) {
            if (chart.isSetOverlap()) {
                chart.unsetOverlap();
            }
        } else {
            if (overlap < -100 || 100 < overlap) {
                return;
            }
            if (chart.isSetOverlap()) {
                chart.getOverlap().setVal(overlap);
            } else {
                chart.addNewOverlap().setVal(overlap);
            }
        }
    }

    @Override
    public XDDFChartData.Series addSeries(XDDFDataSource<?> category,
            XDDFNumericalDataSource<? extends Number> values) {
        final long index = this.parent.incrementSeriesCount();
        final CTBarSer ctSer = this.chart.addNewSer();
        ctSer.addNewTx();
        ctSer.addNewCat();
        ctSer.addNewVal();
        ctSer.addNewIdx().setVal(index);
        ctSer.addNewOrder().setVal(index);
        final Series added = new Series(ctSer, category, values);
        this.series.add(added);
        return added;
    }

    public class Series extends XDDFChartData.Series {
        private CTBarSer series;

        protected Series(CTBarSer series, XDDFDataSource<?> category,
                XDDFNumericalDataSource<? extends Number> values) {
            super(category, values);
            this.series = series;
        }

        protected Series(CTBarSer series, CTAxDataSource category, CTNumDataSource values) {
            super(XDDFDataSourcesFactory.fromDataSource(category), XDDFDataSourcesFactory.fromDataSource(values));
            this.series = series;
        }

        /**
         * @since 5.2.3
         */
        public CTBarSer getCTBarSer() {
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

        /**
         * @since 4.1.2
         */
        public boolean getInvertIfNegative() {
            if (series.isSetInvertIfNegative()) {
                return series.getInvertIfNegative().getVal();
            }
            return false;
        }

        /**
         * @since 4.1.2
         */
        public void setInvertIfNegative(boolean invertIfNegative) {
            if (series.isSetInvertIfNegative()) {
                series.getInvertIfNegative().setVal(invertIfNegative);
            } else {
                series.addNewInvertIfNegative().setVal(invertIfNegative);
            }
        }

        /**
         * @return the 3D shape of the bars, or null if unset
         * @since 6.1.0
         */
        public Shape getShape() {
            return series.isSetShape() ? Shape.valueOf(series.getShape().getVal()) : null;
        }

        /**
         * @param shape the 3D shape of the bars, or null to unset it
         * @since 6.1.0
         */
        public void setShape(Shape shape) {
            if (shape == null) {
                if (series.isSetShape()) {
                    series.unsetShape();
                }
            } else if (series.isSetShape()) {
                series.getShape().setVal(shape.underlying);
            } else {
                series.addNewShape().setVal(shape.underlying);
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
            return XDDFDataLabels.getOrCreate(series.isSetDLbls(), series::getDLbls, series::addNewDLbls, XDDFBarChartData.this.parent);
        }

        /**
         * @return the trendlines of this series
         * @since 6.1.0
         */
        public List<XDDFTrendline> getTrendlines() {
            return XDDFTrendline.list(series.getTrendlineArray(), XDDFBarChartData.this.parent);
        }

        /**
         * @return a new trendline added to this series
         * @since 6.1.0
         */
        public XDDFTrendline addNewTrendline() {
            return XDDFTrendline.of(series.addNewTrendline(), XDDFBarChartData.this.parent);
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

        @Override
        protected CTAxDataSource getAxDS() {
            return series.getCat();
        }

        @Override
        protected CTNumDataSource getNumDS() {
            return series.getVal();
        }

        @Override
        protected void setIndex(long index) {
            series.getIdx().setVal(index);
        }

        @Override
        protected void setOrder(long order) {
            series.getOrder().setVal(order);
        }

        @Override
        protected List<CTDPt> getDPtList() {
            return series.getDPtList();
        }
    }
}
