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

package org.apache.poi.xddf.usermodel;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualDrawingShapeProps;

/**
 * The non-visual shape properties of a drawing element.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFNonVisualDrawingShapeProperties {
    private final CTNonVisualDrawingShapeProps props;

    @Internal
    public XDDFNonVisualDrawingShapeProperties(CTNonVisualDrawingShapeProps props) {
        this.props = props;
    }

    @Internal
    public static XDDFNonVisualDrawingShapeProperties of(CTNonVisualDrawingShapeProps props) {
        return props == null ? null : new XDDFNonVisualDrawingShapeProperties(props);
    }

    @Internal
    public static XDDFNonVisualDrawingShapeProperties of(XmlObject object) {
        return object instanceof CTNonVisualDrawingShapeProps props
            ? new XDDFNonVisualDrawingShapeProperties(props)
            : null;
    }

    @Internal
    public CTNonVisualDrawingShapeProps getXmlObject() {
        return props;
    }

    /**
     * @return whether this shape is a text box, or null if unset
     */
    public Boolean isTextBox() {
        return props.isSetTxBox() ? props.getTxBox() : null;
    }

    /**
     * @param textBox whether this shape is a text box, or null to unset
     */
    public void setTextBox(Boolean textBox) {
        if (textBox == null) {
            if (props.isSetTxBox()) {
                props.unsetTxBox();
            }
        } else {
            props.setTxBox(textBox);
        }
    }

    public XDDFExtensionList getExtensionList() {
        return props.isSetExtLst() ? new XDDFExtensionList(props.getExtLst()) : null;
    }

    public XDDFExtensionList getOrCreateExtensionList() {
        return new XDDFExtensionList(props.isSetExtLst() ? props.getExtLst() : props.addNewExtLst());
    }
}
