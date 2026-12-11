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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDispUnitsLbl;

/**
 * The label of the display units of a value axis.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFDisplayUnitsLabel {
    private final CTDispUnitsLbl label;
    private final TextContainer parent;

    @Internal
    public XDDFDisplayUnitsLabel(CTDispUnitsLbl label) {
        this(label, null);
    }

    @Internal
    public XDDFDisplayUnitsLabel(CTDispUnitsLbl label, TextContainer parent) {
        this.label = label;
        this.parent = parent;
    }

    @Internal
    public static XDDFDisplayUnitsLabel of(CTDispUnitsLbl label) {
        return of(label, null);
    }

    @Internal
    public static XDDFDisplayUnitsLabel of(CTDispUnitsLbl label, TextContainer parent) {
        return label == null ? null : new XDDFDisplayUnitsLabel(label, parent);
    }

    @Internal
    public CTDispUnitsLbl getXmlObject() {
        return label;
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
