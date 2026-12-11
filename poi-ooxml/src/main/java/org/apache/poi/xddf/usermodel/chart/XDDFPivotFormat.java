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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPivotFmt;

/**
 * The formatting of a single data point in a chart based on a pivot table.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFPivotFormat {
    private final CTPivotFmt format;
    private final TextContainer parent;

    @Internal
    public XDDFPivotFormat(CTPivotFmt format) {
        this(format, null);
    }

    @Internal
    public XDDFPivotFormat(CTPivotFmt format, TextContainer parent) {
        this.format = format;
        this.parent = parent;
    }

    @Internal
    public static XDDFPivotFormat of(CTPivotFmt format) {
        return of(format, null);
    }

    @Internal
    public static XDDFPivotFormat of(CTPivotFmt format, TextContainer parent) {
        return format == null ? null : new XDDFPivotFormat(format, parent);
    }

    @Internal
    public CTPivotFmt getXmlObject() {
        return format;
    }

    /**
     * @return the index of the data point this format applies to
     */
    public long getIndex() {
        return format.getIdx().getVal();
    }

    public XDDFShapeProperties getShapeProperties() {
        return format.isSetSpPr() ? new XDDFShapeProperties(format.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(format.isSetSpPr() ? format.getSpPr() : format.addNewSpPr());
    }

    public XDDFTextBody getTextProperties() {
        return format.isSetTxPr() ? new XDDFTextBody(parent, format.getTxPr()) : null;
    }

    public XDDFTextBody getOrCreateTextProperties() {
        return new XDDFTextBody(parent, format.isSetTxPr() ? format.getTxPr() : format.addNewTxPr());
    }

    /**
     * @return the data label of this data point, or null if unset
     */
    public XDDFDataLabel getDataLabel() {
        return format.isSetDLbl() ? new XDDFDataLabel(format.getDLbl(), parent) : null;
    }

    /**
     * @return the data label of this data point, creating it if necessary
     */
    public XDDFDataLabel getOrCreateDataLabel() {
        return new XDDFDataLabel(format.isSetDLbl() ? format.getDLbl() : format.addNewDLbl(), parent);
    }
}
