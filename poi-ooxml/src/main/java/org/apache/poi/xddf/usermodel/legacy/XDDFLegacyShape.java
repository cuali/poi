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
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlShape;

/**
 * A legacy (VML-compatible) drawing shape.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLegacyShape {
    private final CTGvmlShape shape;

    @Internal
    public XDDFLegacyShape(CTGvmlShape shape) {
        this.shape = shape;
    }

    @Internal
    public static XDDFLegacyShape of(CTGvmlShape shape) {
        return shape == null ? null : new XDDFLegacyShape(shape);
    }

    @Internal
    public static XDDFLegacyShape of(XmlObject object) {
        return object instanceof CTGvmlShape shape ? new XDDFLegacyShape(shape) : null;
    }

    @Internal
    public CTGvmlShape getXmlObject() {
        return shape;
    }

    public XDDFLegacyShapeNonVisual getNonVisualShapeProperties() {
        return XDDFLegacyShapeNonVisual.of(shape.getNvSpPr());
    }

    /**
     * @return the shape properties, or null if unset
     */
    public XDDFShapeProperties getShapeProperties() {
        return shape.getSpPr() == null ? null : new XDDFShapeProperties(shape.getSpPr());
    }

    /**
     * @return the shape properties, creating them if necessary
     */
    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(shape.getSpPr() == null ? shape.addNewSpPr() : shape.getSpPr());
    }

    /**
     * @return the shape style, or null if unset
     */
    public XDDFShapeStyle getShapeStyle() {
        return XDDFShapeStyle.of(shape.getStyle());
    }

    /**
     * @return the shape style, creating it if necessary
     */
    public XDDFShapeStyle getOrCreateShapeStyle() {
        return XDDFShapeStyle.of(shape.isSetStyle() ? shape.getStyle() : shape.addNewStyle());
    }

    public void unsetShapeStyle() {
        if (shape.isSetStyle()) {
            shape.unsetStyle();
        }
    }

    /**
     * @return the text of this shape, or null if unset
     */
    public XDDFLegacyTextShape getTextShape() {
        return XDDFLegacyTextShape.of(shape.getTxSp());
    }

    /**
     * @return the text of this shape, creating it if necessary
     */
    public XDDFLegacyTextShape getOrCreateTextShape() {
        return XDDFLegacyTextShape.of(shape.isSetTxSp() ? shape.getTxSp() : shape.addNewTxSp());
    }

    public void unsetTextShape() {
        if (shape.isSetTxSp()) {
            shape.unsetTxSp();
        }
    }

    public XDDFExtensionList getExtensionList() {
        return shape.isSetExtLst() ? new XDDFExtensionList(shape.getExtLst()) : null;
    }
}
