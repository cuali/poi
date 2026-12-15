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

package org.apache.poi.xddf.usermodel.legacy;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.apache.poi.xddf.usermodel.XDDFExtensionList;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.XDDFShapeStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlConnector;

/**
 * A legacy (VML-compatible) drawing connector.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLegacyConnector {
    private final CTGvmlConnector connector;

    @Internal
    public XDDFLegacyConnector(CTGvmlConnector connector) {
        this.connector = connector;
    }

    @Internal
    public static XDDFLegacyConnector of(CTGvmlConnector connector) {
        return connector == null ? null : new XDDFLegacyConnector(connector);
    }

    @Internal
    public static XDDFLegacyConnector of(XmlObject object) {
        return object instanceof CTGvmlConnector connector ? new XDDFLegacyConnector(connector) : null;
    }

    @Internal
    public CTGvmlConnector getXmlObject() {
        return connector;
    }

    public XDDFLegacyConnectorNonVisual getNonVisualConnectorProperties() {
        return XDDFLegacyConnectorNonVisual.of(connector.getNvCxnSpPr());
    }

    /**
     * @return the shape properties, or null if unset
     */
    public XDDFShapeProperties getShapeProperties() {
        return connector.getSpPr() == null ? null : new XDDFShapeProperties(connector.getSpPr());
    }

    /**
     * @return the shape properties, creating them if necessary
     */
    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(
            connector.getSpPr() == null ? connector.addNewSpPr() : connector.getSpPr());
    }

    /**
     * @return the shape style, or null if unset
     */
    public XDDFShapeStyle getShapeStyle() {
        return XDDFShapeStyle.of(connector.getStyle());
    }

    /**
     * @return the shape style, creating it if necessary
     */
    public XDDFShapeStyle getOrCreateShapeStyle() {
        return XDDFShapeStyle.of(connector.isSetStyle() ? connector.getStyle() : connector.addNewStyle());
    }

    public void unsetShapeStyle() {
        if (connector.isSetStyle()) {
            connector.unsetStyle();
        }
    }

    public XDDFExtensionList getExtensionList() {
        return connector.isSetExtLst() ? new XDDFExtensionList(connector.getExtLst()) : null;
    }
}
