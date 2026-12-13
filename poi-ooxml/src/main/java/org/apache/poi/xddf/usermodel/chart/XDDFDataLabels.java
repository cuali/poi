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

import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.function.Supplier;

import org.apache.poi.ooxml.MicrosoftNamespaces;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.text.TextContainer;
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import javax.xml.namespace.QName;

import org.openxmlformats.schemas.drawingml.x2006.chart.CTBoolean;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbl;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbls;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLblPos;

import com.microsoft.schemas.office.drawing.x2012.chart.DatalabelsRangeDocument;
import com.microsoft.schemas.office.drawing.x2012.chart.ShowDataLabelsRangeDocument;

/**
 * The data labels of a chart series.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFDataLabels {
    private final CTDLbls labels;
    private final TextContainer parent;

    @Internal
    public XDDFDataLabels(CTDLbls labels) {
        this(labels, null);
    }

    @Internal
    public XDDFDataLabels(CTDLbls labels, TextContainer parent) {
        this.labels = labels;
        this.parent = parent;
    }

    @Internal
    public static XDDFDataLabels of(CTDLbls labels) {
        return of(labels, null);
    }

    @Internal
    public static XDDFDataLabels of(CTDLbls labels, TextContainer parent) {
        return labels == null ? null : new XDDFDataLabels(labels, parent);
    }

    /**
     * Wraps the data labels of a chart element, creating them if necessary.
     *
     * @param isSet whether the data labels are set
     * @param getter the getter of the data labels
     * @param creator the creator of the data labels
     * @param parent the parent text container, may be null
     * @return the wrapped data labels
     */
    static XDDFDataLabels getOrCreate(boolean isSet, Supplier<CTDLbls> getter, Supplier<CTDLbls> creator,
            TextContainer parent) {
        return of(isSet ? getter.get() : creator.get(), parent);
    }

    @Internal
    public CTDLbls getXmlObject() {
        return labels;
    }

    public int countDataLabels() {
        return labels.sizeOfDLblArray();
    }

    public List<XDDFDataLabel> getDataLabels() {
        final int size = labels.sizeOfDLblArray();
        List<XDDFDataLabel> result = new ArrayList<>(size);
        for (int i = 0; i < size; i++) {
            result.add(new XDDFDataLabel(labels.getDLblArray(i), parent));
        }
        return Collections.unmodifiableList(result);
    }

    public XDDFDataLabel getDataLabel(int index) {
        return labels.sizeOfDLblArray() <= index ? null : new XDDFDataLabel(labels.getDLblArray(index), parent);
    }

    public XDDFDataLabel addDataLabel() {
        return new XDDFDataLabel(labels.addNewDLbl(), parent);
    }

    public void removeDataLabel(int index) {
        labels.removeDLbl(index);
    }

    public Boolean getDelete() {
        return labels.isSetDelete() ? labels.getDelete().getVal() : null;
    }

    public void setDelete(Boolean delete) {
        if (delete == null) {
            if (labels.isSetDelete()) {
                labels.unsetDelete();
            }
        } else {
            (labels.isSetDelete() ? labels.getDelete() : labels.addNewDelete()).setVal(delete);
        }
    }

    public Boolean getShowLegendKey() {
        return getBoolean(labels.isSetShowLegendKey() ? labels.getShowLegendKey() : null);
    }

    public void setShowLegendKey(Boolean show) {
        setBoolean(show, labels.isSetShowLegendKey(), labels::getShowLegendKey,
            labels::addNewShowLegendKey, labels::unsetShowLegendKey);
    }

    public Boolean getShowValue() {
        return getBoolean(labels.isSetShowVal() ? labels.getShowVal() : null);
    }

    public void setShowValue(Boolean show) {
        setBoolean(show, labels.isSetShowVal(), labels::getShowVal,
            labels::addNewShowVal, labels::unsetShowVal);
    }

    public Boolean getShowCategoryName() {
        return getBoolean(labels.isSetShowCatName() ? labels.getShowCatName() : null);
    }

    public void setShowCategoryName(Boolean show) {
        setBoolean(show, labels.isSetShowCatName(), labels::getShowCatName,
            labels::addNewShowCatName, labels::unsetShowCatName);
    }

    public Boolean getShowSeriesName() {
        return getBoolean(labels.isSetShowSerName() ? labels.getShowSerName() : null);
    }

    public void setShowSeriesName(Boolean show) {
        setBoolean(show, labels.isSetShowSerName(), labels::getShowSerName,
            labels::addNewShowSerName, labels::unsetShowSerName);
    }

    public Boolean getShowPercent() {
        return getBoolean(labels.isSetShowPercent() ? labels.getShowPercent() : null);
    }

    public void setShowPercent(Boolean show) {
        setBoolean(show, labels.isSetShowPercent(), labels::getShowPercent,
            labels::addNewShowPercent, labels::unsetShowPercent);
    }

    public Boolean getShowBubbleSize() {
        return getBoolean(labels.isSetShowBubbleSize() ? labels.getShowBubbleSize() : null);
    }

    public void setShowBubbleSize(Boolean show) {
        setBoolean(show, labels.isSetShowBubbleSize(), labels::getShowBubbleSize,
            labels::addNewShowBubbleSize, labels::unsetShowBubbleSize);
    }

    public String getSeparator() {
        return labels.isSetSeparator() ? labels.getSeparator() : null;
    }

    public void setSeparator(String separator) {
        if (separator == null) {
            if (labels.isSetSeparator()) {
                labels.unsetSeparator();
            }
        } else {
            labels.setSeparator(separator);
        }
    }

    public DataLabelPosition getPosition() {
        return labels.isSetDLblPos() ? DataLabelPosition.valueOf(labels.getDLblPos().getVal()) : null;
    }

    public void setPosition(DataLabelPosition position) {
        if (position == null) {
            if (labels.isSetDLblPos()) {
                labels.unsetDLblPos();
            }
        } else {
            CTDLblPos pos = labels.isSetDLblPos() ? labels.getDLblPos() : labels.addNewDLblPos();
            pos.setVal(position.underlying);
        }
    }

    public XDDFShapeProperties getShapeProperties() {
        return labels.isSetSpPr() ? new XDDFShapeProperties(labels.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(labels.isSetSpPr() ? labels.getSpPr() : labels.addNewSpPr());
    }

    public XDDFTextBody getTextProperties() {
        return labels.isSetTxPr() ? new XDDFTextBody(parent, labels.getTxPr()) : null;
    }

    public XDDFTextBody getOrCreateTextProperties() {
        return new XDDFTextBody(parent, labels.isSetTxPr() ? labels.getTxPr() : labels.addNewTxPr());
    }

    public Boolean getShowLeaderLines() {
        return getBoolean(labels.isSetShowLeaderLines() ? labels.getShowLeaderLines() : null);
    }

    public void setShowLeaderLines(Boolean show) {
        setBoolean(show, labels.isSetShowLeaderLines(), labels::getShowLeaderLines,
            labels::addNewShowLeaderLines, labels::unsetShowLeaderLines);
    }

    public XDDFShapeProperties getLeaderLinesShapeProperties() {
        return labels.isSetLeaderLines() && labels.getLeaderLines().isSetSpPr()
            ? new XDDFShapeProperties(labels.getLeaderLines().getSpPr())
            : null;
    }

    public XDDFShapeProperties getOrCreateLeaderLinesShapeProperties() {
        if (!labels.isSetLeaderLines()) {
            labels.addNewLeaderLines();
        }
        return new XDDFShapeProperties(labels.getLeaderLines().isSetSpPr()
            ? labels.getLeaderLines().getSpPr()
            : labels.getLeaderLines().addNewSpPr());
    }

    public XDDFChartExtensionList getExtensionList() {
        return XDDFChartExtensionList.get(labels.isSetExtLst(), labels::getExtLst);
    }

    public XDDFChartExtensionList getOrCreateExtensionList() {
        return XDDFChartExtensionList.getOrCreate(labels.isSetExtLst(), labels::getExtLst, labels::addNewExtLst);
    }

    public void setExtensionList(XDDFChartExtensionList list) {
        XDDFChartExtensionList.set(list, labels.isSetExtLst(), labels::getExtLst, labels::addNewExtLst,
            labels::unsetExtLst);
    }

    public void removeExtensionList() {
        XDDFChartExtensionList.remove(labels.isSetExtLst(), labels::unsetExtLst);
    }

    private static final QName SHOW_DATA_LABELS_RANGE_QNAME = new QName(
        MicrosoftNamespaces.NS_DRAWING_2012_CHART, "showDataLabelsRange");

    /**
     * @return the range whose values are used as data labels, or null if not set
     */
    public XDDFDataLabelsRange getDataLabelsRange() {
        XDDFChartExtensionList extensions = getExtensionList();
        return extensions == null ? null
            : extensions.findExtensionContent(XDDFDataLabelsRange.ELEMENT_QNAME)
                .map(XDDFDataLabelsRange::of).orElse(null);
    }

    /**
     * Returns the data labels range, creating the extension if there is none yet.
     *
     * @param extensionUri the uri of a newly created extension
     * @return the data labels range
     */
    public XDDFDataLabelsRange getOrCreateDataLabelsRange(String extensionUri) {
        XDDFDataLabelsRange range = getDataLabelsRange();
        if (range != null) {
            return range;
        }
        var prototype = DatalabelsRangeDocument.Factory.newInstance().addNewDatalabelsRange();
        return XDDFDataLabelsRange.of(getOrCreateExtensionList()
            .getOrCreateExtensionContent(XDDFDataLabelsRange.ELEMENT_QNAME, extensionUri, prototype));
    }

    public boolean removeDataLabelsRange() {
        XDDFChartExtensionList extensions = getExtensionList();
        return extensions != null && extensions.removeExtension(XDDFDataLabelsRange.ELEMENT_QNAME);
    }

    /**
     * @return whether the data labels range is shown, or null if not set
     */
    public Boolean getShowDataLabelsRange() {
        XDDFChartExtensionList extensions = getExtensionList();
        return extensions == null ? null
            : extensions.findExtensionContent(SHOW_DATA_LABELS_RANGE_QNAME)
                .filter(CTBoolean.class::isInstance).map(CTBoolean.class::cast)
                .map(CTBoolean::getVal).orElse(null);
    }

    /**
     * Sets whether the data labels range is shown.
     *
     * @param show the value, or null to unset it
     * @param extensionUri the uri of a newly created extension, ignored if the
     *     extension already exists
     */
    public void setShowDataLabelsRange(Boolean show, String extensionUri) {
        XDDFChartExtensionList extensions = getExtensionList();
        if (show == null) {
            if (extensions != null) {
                extensions.removeExtensionContent(SHOW_DATA_LABELS_RANGE_QNAME);
            }
            return;
        }
        var prototype = ShowDataLabelsRangeDocument.Factory.newInstance().addNewShowDataLabelsRange();
        prototype.setVal(show);
        CTBoolean content = (CTBoolean) getOrCreateExtensionList()
            .getOrCreateExtensionContent(SHOW_DATA_LABELS_RANGE_QNAME, extensionUri, prototype);
        content.setVal(show);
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
