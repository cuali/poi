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
import java.util.Map;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTAxDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBandFmt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBandFmts;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDPt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumDataSource;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTSerTx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTSurfaceChart;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTSurfaceSer;

@Beta
public class XDDFSurfaceChartData extends XDDFChartData {
    private CTSurfaceChart chart;

    @Internal
    protected XDDFSurfaceChartData(
            XDDFChart parent,
            CTSurfaceChart chart,
            Map<Long, XDDFChartAxis> categories,
            Map<Long, XDDFValueAxis> values) {
        super(parent);
        this.chart = chart;
        for (CTSurfaceSer series : chart.getSerArray()) {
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
     * Surface chart is not supporting vary color property.
     */

    /**
     * @return the number of band formats
     * @since 6.1.0
     */
    public int getBandFormatCount() {
        return chart.isSetBandFmts() ? chart.getBandFmts().sizeOfBandFmtArray() : 0;
    }

    /**
     * @param index the index of the band format
     * @return the shape properties of the band format, or null if out of bounds
     * @since 6.1.0
     */
    public XDDFShapeProperties getBandFormat(int index) {
        if (!chart.isSetBandFmts() || index < 0 || chart.getBandFmts().sizeOfBandFmtArray() <= index) {
            return null;
        }
        CTBandFmt bandFmt = chart.getBandFmts().getBandFmtArray(index);
        return bandFmt.isSetSpPr() ? new XDDFShapeProperties(bandFmt.getSpPr()) : null;
    }

    /**
     * Adds a band format.
     *
     * @param index the band index
     * @return the shape properties of the new band format
     * @since 6.1.0
     */
    public XDDFShapeProperties addBandFormat(long index) {
        CTBandFmts bandFmts = chart.isSetBandFmts() ? chart.getBandFmts() : chart.addNewBandFmts();
        CTBandFmt bandFmt = bandFmts.addNewBandFmt();
        bandFmt.addNewIdx().setVal(index);
        return new XDDFShapeProperties(bandFmt.addNewSpPr());
    }

    /**
     * @param index the index of the band format to remove
     * @since 6.1.0
     */
    public void removeBandFormat(int index) {
        if (chart.isSetBandFmts()) {
            chart.getBandFmts().removeBandFmt(index);
        }
    }

    @Override
    public void setVaryColors(Boolean varyColors) {
        // nothing to do
    }

    public void defineSeriesAxis(XDDFSeriesAxis seriesAxis) {
        chart.addNewAxId().setVal(seriesAxis.getId());
    }

    public Boolean isWireframe() {
       if (chart.isSetWireframe()) {
           return chart.getWireframe().getVal();
       } else {
           return false;
       }
   }

   public void setWireframe(Boolean show) {
       if (show == null) {
           if (chart.isSetWireframe()) {
               chart.unsetWireframe();
           }
       } else {
           if (chart.isSetWireframe()) {
               chart.getWireframe().setVal(show);
           } else {
               chart.addNewWireframe().setVal(show);
           }
       }
   }

    @Override
    public XDDFChartData.Series addSeries(XDDFDataSource<?> category,
            XDDFNumericalDataSource<? extends Number> values) {
        final long index = this.parent.incrementSeriesCount();
        final CTSurfaceSer ctSer = this.chart.addNewSer();
        ctSer.addNewCat();
        ctSer.addNewVal();
        ctSer.addNewIdx().setVal(index);
        ctSer.addNewOrder().setVal(index);
        final Series added = new Series(ctSer, category, values);
        this.series.add(added);
        return added;
    }

    public class Series extends XDDFChartData.Series {
        private CTSurfaceSer series;

        protected Series(CTSurfaceSer series, XDDFDataSource<?> category,
                XDDFNumericalDataSource<? extends Number> values) {
            super(category, values);
            this.series = series;
        }

        protected Series(CTSurfaceSer series, CTAxDataSource category, CTNumDataSource values) {
            super(XDDFDataSourcesFactory.fromDataSource(category), XDDFDataSourcesFactory.fromDataSource(values));
            this.series = series;
        }

        /**
         * @since 5.2.3
         */
        public CTSurfaceSer getCTSurfaceSer() {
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
       * Surface chart is not supporting show leader lines property
       */
      @Override
      public void setShowLeaderLines(boolean showLeaderLines) {
          // nothing to do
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
            throw new IllegalStateException("Surface data series don't support data point settings.");
        }
    }
}
