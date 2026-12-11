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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTrendlineLbl;

/**
 * The label of a trendline, showing the equation and/or the R-squared value.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTrendlineLabel {
    private final CTTrendlineLbl label;
    private final TextContainer parent;

    @Internal
    public XDDFTrendlineLabel(CTTrendlineLbl label) {
        this(label, null);
    }

    @Internal
    public XDDFTrendlineLabel(CTTrendlineLbl label, TextContainer parent) {
        this.label = label;
        this.parent = parent;
    }

    @Internal
    public static XDDFTrendlineLabel of(CTTrendlineLbl label) {
        return of(label, null);
    }

    @Internal
    public static XDDFTrendlineLabel of(CTTrendlineLbl label, TextContainer parent) {
        return label == null ? null : new XDDFTrendlineLabel(label, parent);
    }

    @Internal
    public CTTrendlineLbl getXmlObject() {
        return label;
    }

    /**
     * @return the number format code, or null if unset
     */
    public String getNumberFormat() {
        return label.isSetNumFmt() ? label.getNumFmt().getFormatCode() : null;
    }

    /**
     * @param formatCode the number format code, or null to unset
     */
    public void setNumberFormat(String formatCode) {
        if (formatCode == null) {
            if (label.isSetNumFmt()) {
                label.unsetNumFmt();
            }
        } else {
            (label.isSetNumFmt() ? label.getNumFmt() : label.addNewNumFmt()).setFormatCode(formatCode);
        }
    }

    /**
     * @return whether the number format is linked to the source cells, or null if unset
     */
    public Boolean getSourceLinked() {
        if (!label.isSetNumFmt() || label.getNumFmt().xgetSourceLinked() == null) {
            return null;
        }
        return label.getNumFmt().getSourceLinked();
    }

    /**
     * @param sourceLinked whether the number format is linked to the source cells,
     *     or null to unset
     */
    public void setSourceLinked(Boolean sourceLinked) {
        if (sourceLinked == null) {
            if (label.isSetNumFmt() && label.getNumFmt().isSetSourceLinked()) {
                label.getNumFmt().unsetSourceLinked();
            }
        } else {
            (label.isSetNumFmt() ? label.getNumFmt() : label.addNewNumFmt()).setSourceLinked(sourceLinked);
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
}
