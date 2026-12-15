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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDispUnits;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDouble;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumFmt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPlotArea;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTScaling;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTickLblPos;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTickMark;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTUnsignedInt;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTValAx;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBody;

@Beta
public class XDDFValueAxis extends XDDFChartAxis {

    private CTValAx ctValAx;

    public XDDFValueAxis(CTPlotArea plotArea, AxisPosition position) {
        initializeAxis(plotArea, position);
    }

    public XDDFValueAxis(CTValAx ctValAx) {
        this.ctValAx = ctValAx;
    }

    @Override
    public XDDFShapeProperties getOrAddMajorGridProperties() {
        CTChartLines majorGridlines;
        if (ctValAx.isSetMajorGridlines()) {
            majorGridlines = ctValAx.getMajorGridlines();
        } else {
            majorGridlines = ctValAx.addNewMajorGridlines();
        }
        return new XDDFShapeProperties(getOrAddLinesProperties(majorGridlines));
    }

    @Override
    public XDDFShapeProperties getOrAddMinorGridProperties() {
        CTChartLines minorGridlines;
        if (ctValAx.isSetMinorGridlines()) {
            minorGridlines = ctValAx.getMinorGridlines();
        } else {
            minorGridlines = ctValAx.addNewMinorGridlines();
        }
        return new XDDFShapeProperties(getOrAddLinesProperties(minorGridlines));
    }

    @Override
    public XDDFShapeProperties getOrAddShapeProperties() {
        CTShapeProperties properties;
        if (ctValAx.isSetSpPr()) {
            properties = ctValAx.getSpPr();
        } else {
            properties = ctValAx.addNewSpPr();
        }
        return new XDDFShapeProperties(properties);
    }

    /**
     * @since 4.0.2
     */
    @Override
    public XDDFRunProperties getOrAddTextProperties() {
        CTTextBody text;
        if (ctValAx.isSetTxPr()) {
            text = ctValAx.getTxPr();
        } else {
            text = ctValAx.addNewTxPr();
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
        return ctValAx.isSetTitle() ? new XDDFTitle(parent, ctValAx.getTitle()) : null;
    }

    @Override
    public void setTitle(String text) {
        if (!ctValAx.isSetTitle()) {
            ctValAx.addNewTitle();
        }
        XDDFTitle title = new XDDFTitle(parent, ctValAx.getTitle());
        title.setOverlay(false);
        title.setText(text);
    }

    @Override
    public boolean isSetMinorUnit() {
        return ctValAx.isSetMinorUnit();
    }

    @Override
    public void setMinorUnit(double minor) {
        if (Double.isNaN(minor)) {
            if (ctValAx.isSetMinorUnit()) {
                ctValAx.unsetMinorUnit();
            }
        } else {
            if (ctValAx.isSetMinorUnit()) {
                ctValAx.getMinorUnit().setVal(minor);
            } else {
                ctValAx.addNewMinorUnit().setVal(minor);
            }
        }
    }

    @Override
    public double getMinorUnit() {
        if (ctValAx.isSetMinorUnit()) {
            return ctValAx.getMinorUnit().getVal();
        } else {
            return Double.NaN;
        }
    }

    @Override
    public boolean isSetMajorUnit() {
        return ctValAx.isSetMajorUnit();
    }

    @Override
    public void setMajorUnit(double major) {
        if (Double.isNaN(major)) {
            if (ctValAx.isSetMajorUnit()) {
                ctValAx.unsetMajorUnit();
            }
        } else {
            if (ctValAx.isSetMajorUnit()) {
                ctValAx.getMajorUnit().setVal(major);
            } else {
                ctValAx.addNewMajorUnit().setVal(major);
            }
        }
    }

    @Override
    public double getMajorUnit() {
        if (ctValAx.isSetMajorUnit()) {
            return ctValAx.getMajorUnit().getVal();
        } else {
            return Double.NaN;
        }
    }

    @Override
    public void crossAxis(XDDFChartAxis axis) {
        ctValAx.getCrossAx().setVal(axis.getId());
    }

    @Override
    protected CTUnsignedInt getCTAxId() {
        return ctValAx.getAxId();
    }

    @Override
    protected CTAxPos getCTAxPos() {
        return ctValAx.getAxPos();
    }

    @Override
    public boolean hasNumberFormat() {
        return ctValAx.isSetNumFmt();
    }

    /**
     * @return the built-in display unit, or null if unset
     * @since 6.1.0
     */
    public BuiltInUnit getDisplayUnits() {
        return ctValAx.isSetDispUnits() && ctValAx.getDispUnits().isSetBuiltInUnit()
            && ctValAx.getDispUnits().getBuiltInUnit().xgetVal() != null
            ? BuiltInUnit.valueOf(ctValAx.getDispUnits().getBuiltInUnit().getVal())
            : null;
    }

    /**
     * @param unit the built-in display unit, or null to unset
     * @since 6.1.0
     */
    public void setDisplayUnits(BuiltInUnit unit) {
        if (unit == null) {
            if (ctValAx.isSetDispUnits() && ctValAx.getDispUnits().isSetBuiltInUnit()) {
                ctValAx.getDispUnits().unsetBuiltInUnit();
            }
        } else {
            CTDispUnits dispUnits = ctValAx.isSetDispUnits() ? ctValAx.getDispUnits() : ctValAx.addNewDispUnits();
            if (dispUnits.isSetCustUnit()) {
                dispUnits.unsetCustUnit();
            }
            (dispUnits.isSetBuiltInUnit() ? dispUnits.getBuiltInUnit() : dispUnits.addNewBuiltInUnit())
                .setVal(unit.underlying);
        }
    }

    /**
     * @return the custom display unit, or null if unset
     * @since 6.1.0
     */
    public Double getDisplayUnitsCustom() {
        return ctValAx.isSetDispUnits() && ctValAx.getDispUnits().isSetCustUnit()
            ? ctValAx.getDispUnits().getCustUnit().getVal()
            : null;
    }

    /**
     * @param unit the custom display unit, or null to unset
     * @since 6.1.0
     */
    public void setDisplayUnitsCustom(Double unit) {
        if (unit == null) {
            if (ctValAx.isSetDispUnits() && ctValAx.getDispUnits().isSetCustUnit()) {
                ctValAx.getDispUnits().unsetCustUnit();
            }
        } else {
            CTDispUnits dispUnits = ctValAx.isSetDispUnits() ? ctValAx.getDispUnits() : ctValAx.addNewDispUnits();
            if (dispUnits.isSetBuiltInUnit()) {
                dispUnits.unsetBuiltInUnit();
            }
            (dispUnits.isSetCustUnit() ? dispUnits.getCustUnit() : dispUnits.addNewCustUnit()).setVal(unit);
        }
    }

    /**
     * @return the display units label, or null if unset
     * @since 6.1.0
     */
    public XDDFDisplayUnitsLabel getDisplayUnitsLabel() {
        return ctValAx.isSetDispUnits() && ctValAx.getDispUnits().isSetDispUnitsLbl()
            ? XDDFDisplayUnitsLabel.of(ctValAx.getDispUnits().getDispUnitsLbl(), parent)
            : null;
    }

    /**
     * @return the display units label, creating it if necessary
     * @since 6.1.0
     */
    public XDDFDisplayUnitsLabel getOrCreateDisplayUnitsLabel() {
        CTDispUnits dispUnits = ctValAx.isSetDispUnits() ? ctValAx.getDispUnits() : ctValAx.addNewDispUnits();
        return XDDFDisplayUnitsLabel.of(dispUnits.isSetDispUnitsLbl()
            ? dispUnits.getDispUnitsLbl()
            : dispUnits.addNewDispUnitsLbl(), parent);
    }

    /**
     * Removes the display units label.
     *
     * @since 6.1.0
     */
    public void removeDisplayUnitsLabel() {
        if (ctValAx.isSetDispUnits() && ctValAx.getDispUnits().isSetDispUnitsLbl()) {
            ctValAx.getDispUnits().unsetDispUnitsLbl();
        }
    }

    @Override
    protected CTNumFmt getCTNumFmt() {
        if (ctValAx.isSetNumFmt()) {
            return ctValAx.getNumFmt();
        }
        return ctValAx.addNewNumFmt();
    }

    @Override
    protected CTScaling getCTScaling() {
        return ctValAx.getScaling();
    }

    @Override
    protected CTCrosses getCTCrosses() {
        CTCrosses crosses = ctValAx.getCrosses();
        if (crosses == null) {
            return ctValAx.addNewCrosses();
        } else {
            return crosses;
        }
    }

    @Override
    protected CTDouble getCTCrossesAt(boolean create) {
        if (ctValAx.isSetCrossesAt()) {
            return ctValAx.getCrossesAt();
        }
        return create ? ctValAx.addNewCrossesAt() : null;
    }

    @Override
    protected void unsetCrossesAt() {
        if (ctValAx.isSetCrossesAt()) {
            ctValAx.unsetCrossesAt();
        }
    }

    @Override
    protected void unsetCrosses() {
        if (ctValAx.isSetCrosses()) {
            ctValAx.unsetCrosses();
        }
    }

    @Override
    protected CTBoolean getDelete() {
        return ctValAx.getDelete();
    }

    @Override
    protected CTTickMark getMajorCTTickMark() {
        return ctValAx.getMajorTickMark();
    }

    @Override
    protected CTTickMark getMinorCTTickMark() {
        return ctValAx.getMinorTickMark();
    }

    @Override
    protected CTTickLblPos getCTTickLblPos() {
        return ctValAx.getTickLblPos();
    }

    public AxisCrossBetween getCrossBetween() {
        return AxisCrossBetween.valueOf(ctValAx.getCrossBetween().getVal());
    }

    public void setCrossBetween(AxisCrossBetween crossBetween) {
        ctValAx.getCrossBetween().setVal(crossBetween.underlying);
    }


    @Override
    protected CTUnsignedInt getCTCrossAx() {
        return ctValAx.getCrossAx();
    }

    @Override
    protected CTExtensionList getCTExtLst(boolean create) {
        if (ctValAx.isSetExtLst()) {
            return ctValAx.getExtLst();
        }
        return create ? ctValAx.addNewExtLst() : null;
    }

    @Override
    protected void unsetExtLst() {
        if (ctValAx.isSetExtLst()) {
            ctValAx.unsetExtLst();
        }
    }

    private void initializeAxis(CTPlotArea plotArea, AxisPosition position) {
        final long id = getNextAxId(plotArea);
        ctValAx = plotArea.addNewValAx();
        ctValAx.addNewAxId().setVal(id);
        ctValAx.addNewAxPos();
        ctValAx.addNewScaling();
        ctValAx.addNewCrossBetween();
        ctValAx.addNewCrosses();
        ctValAx.addNewCrossAx();
        ctValAx.addNewTickLblPos();
        ctValAx.addNewDelete();
        ctValAx.addNewMajorTickMark();
        ctValAx.addNewMinorTickMark();

        setPosition(position);
        setOrientation(AxisOrientation.MIN_MAX);
        setCrossBetween(AxisCrossBetween.MIDPOINT_CATEGORY);
        setCrosses(AxisCrosses.AUTO_ZERO);
        setVisible(true);
        setMajorTickMark(AxisTickMark.CROSS);
        setMinorTickMark(AxisTickMark.NONE);
        setTickLabelPosition(AxisTickLabelPosition.NEXT_TO);
    }
}
