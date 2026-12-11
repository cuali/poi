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

import org.apache.poi.util.Beta;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.text.XDDFRunProperties;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTAxPos;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBoolean;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTChartLines;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTCrosses;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTExtensionList;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDouble;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDateAx;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumFmt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTScaling;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTickLblPos;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTickMark;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTUnsignedInt;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBody;

/**
 * Date axis type. Currently only implements the same values as
 * {@link XDDFCategoryAxis}, since the two are nearly identical.
 */
@Beta
public class XDDFDateAxis extends XDDFChartAxis {

    private CTDateAx ctDateAx;

    public XDDFDateAxis(CTPlotArea plotArea, AxisPosition position) {
        initializeAxis(plotArea, position);
    }

    public XDDFDateAxis(CTDateAx ctDateAx) {
        this.ctDateAx = ctDateAx;
    }

    @Override
    public XDDFShapeProperties getOrAddMajorGridProperties() {
        CTChartLines majorGridlines;
        if (ctDateAx.isSetMajorGridlines()) {
            majorGridlines = ctDateAx.getMajorGridlines();
        } else {
            majorGridlines = ctDateAx.addNewMajorGridlines();
        }
        return new XDDFShapeProperties(getOrAddLinesProperties(majorGridlines));
    }

    @Override
    public XDDFShapeProperties getOrAddMinorGridProperties() {
        CTChartLines minorGridlines;
        if (ctDateAx.isSetMinorGridlines()) {
            minorGridlines = ctDateAx.getMinorGridlines();
        } else {
            minorGridlines = ctDateAx.addNewMinorGridlines();
        }
        return new XDDFShapeProperties(getOrAddLinesProperties(minorGridlines));
    }

    @Override
    public XDDFShapeProperties getOrAddShapeProperties() {
        CTShapeProperties properties;
        if (ctDateAx.isSetSpPr()) {
            properties = ctDateAx.getSpPr();
        } else {
            properties = ctDateAx.addNewSpPr();
        }
        return new XDDFShapeProperties(properties);
    }

    /**
     * @since 4.0.2
     */
    @Override
    public XDDFRunProperties getOrAddTextProperties() {
        CTTextBody text;
        if (ctDateAx.isSetTxPr()) {
            text = ctDateAx.getTxPr();
        } else {
            text = ctDateAx.addNewTxPr();
        }
        return new XDDFRunProperties(getOrAddTextProperties(text));
    }

    /**
     * @since 4.0.1
     */
    /**
     * @return the title of the axis, or null if unset
     * @since 6.1.0
     */
    public XDDFTitle getTitle() {
        return ctDateAx.isSetTitle() ? new XDDFTitle(parent, ctDateAx.getTitle()) : null;
    }

    @Override
    public void setTitle(String text) {
        if (!ctDateAx.isSetTitle()) {
            ctDateAx.addNewTitle();
        }
        XDDFTitle title = new XDDFTitle(parent, ctDateAx.getTitle());
        title.setOverlay(false);
        title.setText(text);
    }

    @Override
    public boolean isSetMinorUnit() {
        return ctDateAx.isSetMinorUnit();
    }

    @Override
    public void setMinorUnit(double minor) {
        if (Double.isNaN(minor)) {
            if (ctDateAx.isSetMinorUnit()) {
                ctDateAx.unsetMinorUnit();
            }
        } else {
            if (ctDateAx.isSetMinorUnit()) {
                ctDateAx.getMinorUnit().setVal(minor);
            } else {
                ctDateAx.addNewMinorUnit().setVal(minor);
            }
        }
    }

    @Override
    public double getMinorUnit() {
        if (ctDateAx.isSetMinorUnit()) {
            return ctDateAx.getMinorUnit().getVal();
        } else {
            return Double.NaN;
        }
    }

    @Override
    public boolean isSetMajorUnit() {
        return ctDateAx.isSetMajorUnit();
    }

    @Override
    public void setMajorUnit(double major) {
        if (Double.isNaN(major)) {
            if (ctDateAx.isSetMajorUnit()) {
                ctDateAx.unsetMajorUnit();
            }
        } else {
            if (ctDateAx.isSetMajorUnit()) {
                ctDateAx.getMajorUnit().setVal(major);
            } else {
                ctDateAx.addNewMajorUnit().setVal(major);
            }
        }
    }

    @Override
    public double getMajorUnit() {
        if (ctDateAx.isSetMajorUnit()) {
            return ctDateAx.getMajorUnit().getVal();
        } else {
            return Double.NaN;
        }
    }

    @Override
    public void crossAxis(XDDFChartAxis axis) {
        ctDateAx.getCrossAx().setVal(axis.getId());
    }

    @Override
    protected CTUnsignedInt getCTAxId() {
        return ctDateAx.getAxId();
    }

    @Override
    protected CTAxPos getCTAxPos() {
        return ctDateAx.getAxPos();
    }

    @Override
    public boolean hasNumberFormat() {
        return ctDateAx.isSetNumFmt();
    }

    /**
     * @return the base time unit, or null if unset
     * @since 6.1.0
     */
    public TimeUnit getBaseTimeUnit() {
        return ctDateAx.isSetBaseTimeUnit() ? TimeUnit.valueOf(ctDateAx.getBaseTimeUnit().getVal()) : null;
    }

    /**
     * @param unit the base time unit, or null to unset
     * @since 6.1.0
     */
    public void setBaseTimeUnit(TimeUnit unit) {
        if (unit == null) {
            if (ctDateAx.isSetBaseTimeUnit()) {
                ctDateAx.unsetBaseTimeUnit();
            }
        } else {
            (ctDateAx.isSetBaseTimeUnit() ? ctDateAx.getBaseTimeUnit() : ctDateAx.addNewBaseTimeUnit())
                .setVal(unit.underlying);
        }
    }

    /**
     * @return the major time unit, or null if unset
     * @since 6.1.0
     */
    public TimeUnit getMajorTimeUnit() {
        return ctDateAx.isSetMajorTimeUnit() ? TimeUnit.valueOf(ctDateAx.getMajorTimeUnit().getVal()) : null;
    }

    /**
     * @param unit the major time unit, or null to unset
     * @since 6.1.0
     */
    public void setMajorTimeUnit(TimeUnit unit) {
        if (unit == null) {
            if (ctDateAx.isSetMajorTimeUnit()) {
                ctDateAx.unsetMajorTimeUnit();
            }
        } else {
            (ctDateAx.isSetMajorTimeUnit() ? ctDateAx.getMajorTimeUnit() : ctDateAx.addNewMajorTimeUnit())
                .setVal(unit.underlying);
        }
    }

    /**
     * @return the minor time unit, or null if unset
     * @since 6.1.0
     */
    public TimeUnit getMinorTimeUnit() {
        return ctDateAx.isSetMinorTimeUnit() ? TimeUnit.valueOf(ctDateAx.getMinorTimeUnit().getVal()) : null;
    }

    /**
     * @param unit the minor time unit, or null to unset
     * @since 6.1.0
     */
    public void setMinorTimeUnit(TimeUnit unit) {
        if (unit == null) {
            if (ctDateAx.isSetMinorTimeUnit()) {
                ctDateAx.unsetMinorTimeUnit();
            }
        } else {
            (ctDateAx.isSetMinorTimeUnit() ? ctDateAx.getMinorTimeUnit() : ctDateAx.addNewMinorTimeUnit())
                .setVal(unit.underlying);
        }
    }

    /**
     * @return whether the axis is automatically scaled, or null if unset
     * @since 6.1.0
     */
    public Boolean getAuto() {
        return ctDateAx.isSetAuto() ? ctDateAx.getAuto().getVal() : null;
    }

    /**
     * @param auto whether the axis is automatically scaled, or null to unset
     * @since 6.1.0
     */
    public void setAuto(Boolean auto) {
        if (auto == null) {
            if (ctDateAx.isSetAuto()) {
                ctDateAx.unsetAuto();
            }
        } else {
            (ctDateAx.isSetAuto() ? ctDateAx.getAuto() : ctDateAx.addNewAuto()).setVal(auto);
        }
    }

    /**
     * @return the label offset as percentage, or null if unset
     * @since 6.1.0
     */
    public Integer getLabelOffset() {
        if (!ctDateAx.isSetLblOffset() || ctDateAx.getLblOffset().xgetVal() == null) {
            return null;
        }
        String value = ctDateAx.getLblOffset().xgetVal().getStringValue();
        return Integer.valueOf(value.endsWith("%") ? value.substring(0, value.length() - 1) : value);
    }

    /**
     * @param percent the label offset as percentage (0-1000), or null to unset
     * @since 6.1.0
     */
    public void setLabelOffset(Integer percent) {
        if (percent == null) {
            if (ctDateAx.isSetLblOffset()) {
                ctDateAx.unsetLblOffset();
            }
        } else if (percent < 0 || 1000 < percent) {
            throw new IllegalArgumentException("Minimum inclusive: 0. Maximum inclusive: 1000.");
        } else {
            (ctDateAx.isSetLblOffset() ? ctDateAx.getLblOffset() : ctDateAx.addNewLblOffset())
                .setVal(percent + "%");
        }
    }

    @Override
    protected CTNumFmt getCTNumFmt() {
        if (ctDateAx.isSetNumFmt()) {
            return ctDateAx.getNumFmt();
        }
        return ctDateAx.addNewNumFmt();
    }

    @Override
    protected CTScaling getCTScaling() {
        return ctDateAx.getScaling();
    }

    @Override
    protected CTCrosses getCTCrosses() {
        CTCrosses crosses = ctDateAx.getCrosses();
        if (crosses == null) {
            return ctDateAx.addNewCrosses();
        } else {
            return crosses;
        }
    }

    @Override
    protected CTDouble getCTCrossesAt(boolean create) {
        if (ctDateAx.isSetCrossesAt()) {
            return ctDateAx.getCrossesAt();
        }
        return create ? ctDateAx.addNewCrossesAt() : null;
    }

    @Override
    protected void unsetCrossesAt() {
        if (ctDateAx.isSetCrossesAt()) {
            ctDateAx.unsetCrossesAt();
        }
    }

    @Override
    protected void unsetCrosses() {
        if (ctDateAx.isSetCrosses()) {
            ctDateAx.unsetCrosses();
        }
    }

    @Override
    protected CTBoolean getDelete() {
        return ctDateAx.getDelete();
    }

    @Override
    protected CTTickMark getMajorCTTickMark() {
        return ctDateAx.getMajorTickMark();
    }

    @Override
    protected CTTickMark getMinorCTTickMark() {
        return ctDateAx.getMinorTickMark();
    }

    @Override
    protected CTTickLblPos getCTTickLblPos() {
        return ctDateAx.getTickLblPos();
    }


    @Override
    protected CTUnsignedInt getCTCrossAx() {
        return ctDateAx.getCrossAx();
    }

    @Override
    protected CTExtensionList getCTExtLst(boolean create) {
        if (ctDateAx.isSetExtLst()) {
            return ctDateAx.getExtLst();
        }
        return create ? ctDateAx.addNewExtLst() : null;
    }

    @Override
    protected void unsetExtLst() {
        if (ctDateAx.isSetExtLst()) {
            ctDateAx.unsetExtLst();
        }
    }

    private void initializeAxis(CTPlotArea plotArea, AxisPosition position) {
        final long id = getNextAxId(plotArea);
        ctDateAx = plotArea.addNewDateAx();
        ctDateAx.addNewAxId().setVal(id);
        ctDateAx.addNewAuto().setVal(false);
        ctDateAx.addNewAxPos();
        ctDateAx.addNewScaling();
        ctDateAx.addNewCrosses();
        ctDateAx.addNewCrossAx();
        ctDateAx.addNewTickLblPos();
        ctDateAx.addNewDelete();
        ctDateAx.addNewMajorTickMark();
        ctDateAx.addNewMinorTickMark();
        ctDateAx.addNewNumFmt().setSourceLinked(true);
        ctDateAx.getNumFmt().setFormatCode("");

        setPosition(position);
        setOrientation(AxisOrientation.MIN_MAX);
        setCrosses(AxisCrosses.AUTO_ZERO);
        setVisible(true);
        setMajorTickMark(AxisTickMark.CROSS);
        setMinorTickMark(AxisTickMark.NONE);
        setTickLabelPosition(AxisTickLabelPosition.NEXT_TO);
    }
}
