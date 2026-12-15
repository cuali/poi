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
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.text.TextContainer;
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTBoolean;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbl;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLblPos;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTNumFmt;

/**
 * The data label of a single data point.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFDataLabel {
    private final CTDLbl label;
    private final TextContainer parent;

    @Internal
    public XDDFDataLabel(CTDLbl label) {
        this(label, null);
    }

    @Internal
    public XDDFDataLabel(CTDLbl label, TextContainer parent) {
        this.label = label;
        this.parent = parent;
    }

    @Internal
    public CTDLbl getXmlObject() {
        return label;
    }

    /**
     * @return the index of the data point this label applies to, or null if unset
     */
    public Long getIndex() {
        return label.getIdx() == null ? null : label.getIdx().getVal();
    }

    /**
     * @param index the index of the data point this label applies to
     */
    public void setIndex(long index) {
        (label.getIdx() == null ? label.addNewIdx() : label.getIdx()).setVal(index);
    }

    public Boolean getDelete() {
        return label.isSetDelete() ? label.getDelete().getVal() : null;
    }

    public void setDelete(Boolean delete) {
        if (delete == null) {
            if (label.isSetDelete()) {
                label.unsetDelete();
            }
        } else {
            (label.isSetDelete() ? label.getDelete() : label.addNewDelete()).setVal(delete);
        }
    }

    public DataLabelPosition getPosition() {
        return label.isSetDLblPos() ? DataLabelPosition.valueOf(label.getDLblPos().getVal()) : null;
    }

    public void setPosition(DataLabelPosition position) {
        if (position == null) {
            if (label.isSetDLblPos()) {
                label.unsetDLblPos();
            }
        } else {
            CTDLblPos pos = label.isSetDLblPos() ? label.getDLblPos() : label.addNewDLblPos();
            pos.setVal(position.underlying);
        }
    }

    public XDDFShapeProperties getShapeProperties() {
        return label.isSetSpPr() ? new XDDFShapeProperties(label.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(label.isSetSpPr() ? label.getSpPr() : label.addNewSpPr());
    }

    public XDDFTextBody getTextProperties() {
        return label.isSetTxPr() ? new XDDFTextBody(parent, label.getTxPr()) : null;
    }

    public XDDFTextBody getOrCreateTextProperties() {
        return new XDDFTextBody(parent, label.isSetTxPr() ? label.getTxPr() : label.addNewTxPr());
    }

    /**
     * @return the layout of this label, or null if none is set
     */
    public XDDFLayout getLayout() {
        return label.isSetLayout() ? new XDDFLayout(label.getLayout()) : null;
    }

    /**
     * @return the layout of this label, creating it if necessary
     */
    public XDDFLayout getOrAddLayout() {
        return new XDDFLayout(label.isSetLayout() ? label.getLayout() : label.addNewLayout());
    }

    /**
     * Removes the layout from this label.
     */
    public void removeLayout() {
        if (label.isSetLayout()) {
            label.unsetLayout();
        }
    }

    /**
     * @return the number format of this label, or null if unset
     */
    public String getNumberFormat() {
        return label.isSetNumFmt() ? label.getNumFmt().getFormatCode() : null;
    }

    /**
     * @param format the number format code, or null to unset it
     */
    public void setNumberFormat(String format) {
        if (format == null) {
            if (label.isSetNumFmt()) {
                label.unsetNumFmt();
            }
        } else {
            CTNumFmt fmt = label.isSetNumFmt() ? label.getNumFmt() : label.addNewNumFmt();
            fmt.setFormatCode(format);
            fmt.setSourceLinked(true);
        }
    }

    public Boolean getShowLegendKey() {
        return getBoolean(label.isSetShowLegendKey() ? label.getShowLegendKey() : null);
    }

    public void setShowLegendKey(Boolean show) {
        setBoolean(show, label.isSetShowLegendKey(), label::getShowLegendKey,
            label::addNewShowLegendKey, label::unsetShowLegendKey);
    }

    public Boolean getShowValue() {
        return getBoolean(label.isSetShowVal() ? label.getShowVal() : null);
    }

    public void setShowValue(Boolean show) {
        setBoolean(show, label.isSetShowVal(), label::getShowVal,
            label::addNewShowVal, label::unsetShowVal);
    }

    public Boolean getShowCategoryName() {
        return getBoolean(label.isSetShowCatName() ? label.getShowCatName() : null);
    }

    public void setShowCategoryName(Boolean show) {
        setBoolean(show, label.isSetShowCatName(), label::getShowCatName,
            label::addNewShowCatName, label::unsetShowCatName);
    }

    public Boolean getShowSeriesName() {
        return getBoolean(label.isSetShowSerName() ? label.getShowSerName() : null);
    }

    public void setShowSeriesName(Boolean show) {
        setBoolean(show, label.isSetShowSerName(), label::getShowSerName,
            label::addNewShowSerName, label::unsetShowSerName);
    }

    public Boolean getShowPercent() {
        return getBoolean(label.isSetShowPercent() ? label.getShowPercent() : null);
    }

    public void setShowPercent(Boolean show) {
        setBoolean(show, label.isSetShowPercent(), label::getShowPercent,
            label::addNewShowPercent, label::unsetShowPercent);
    }

    public Boolean getShowBubbleSize() {
        return getBoolean(label.isSetShowBubbleSize() ? label.getShowBubbleSize() : null);
    }

    public void setShowBubbleSize(Boolean show) {
        setBoolean(show, label.isSetShowBubbleSize(), label::getShowBubbleSize,
            label::addNewShowBubbleSize, label::unsetShowBubbleSize);
    }

    /**
     * @return the separator between the label parts, or null if unset
     */
    public String getSeparator() {
        return label.isSetSeparator() ? label.getSeparator() : null;
    }

    /**
     * @param separator the separator between the label parts, or null to unset it
     */
    public void setSeparator(String separator) {
        if (separator == null) {
            if (label.isSetSeparator()) {
                label.unsetSeparator();
            }
        } else {
            label.setSeparator(separator);
        }
    }

    private static Boolean getBoolean(CTBoolean value) {
        return value == null ? null : value.getVal();
    }

    private static void setBoolean(Boolean value, boolean isSet, java.util.function.Supplier<CTBoolean> getter,
            java.util.function.Supplier<CTBoolean> creator, Runnable unsetter) {
        if (value == null) {
            if (isSet) {
                unsetter.run();
            }
        } else {
            (isSet ? getter.get() : creator.get()).setVal(value);
        }
    }
}
