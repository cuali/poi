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
import org.apache.poi.xddf.usermodel.XDDFTransform2D;
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlTextShape;

/**
 * The text part of a legacy (VML-compatible) drawing shape.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLegacyTextShape {
    private final CTGvmlTextShape textShape;

    @Internal
    public XDDFLegacyTextShape(CTGvmlTextShape textShape) {
        this.textShape = textShape;
    }

    @Internal
    public static XDDFLegacyTextShape of(CTGvmlTextShape textShape) {
        return textShape == null ? null : new XDDFLegacyTextShape(textShape);
    }

    @Internal
    public static XDDFLegacyTextShape of(XmlObject object) {
        return object instanceof CTGvmlTextShape textShape ? new XDDFLegacyTextShape(textShape) : null;
    }

    @Internal
    public CTGvmlTextShape getXmlObject() {
        return textShape;
    }

    /**
     * @return the text body, or null if unset
     */
    public XDDFTextBody getTextBody() {
        return textShape.getTxBody() == null ? null : new XDDFTextBody(null, textShape.getTxBody());
    }

    /**
     * @return the text body, creating it if necessary
     */
    public XDDFTextBody getOrCreateTextBody() {
        return new XDDFTextBody(null,
            textShape.getTxBody() == null ? textShape.addNewTxBody() : textShape.getTxBody());
    }

    /**
     * @return the use-shape-rectangle marker, or null if unset
     */
    public XDDFLegacyUseShapeRectangle getUseShapeRectangle() {
        return XDDFLegacyUseShapeRectangle.of(textShape.getUseSpRect());
    }

    /**
     * @return the use-shape-rectangle marker, creating it if necessary. The
     *     transform is removed, because both are alternatives.
     */
    public XDDFLegacyUseShapeRectangle getOrCreateUseShapeRectangle() {
        if (textShape.isSetXfrm()) {
            textShape.unsetXfrm();
        }
        return XDDFLegacyUseShapeRectangle.of(
            textShape.isSetUseSpRect() ? textShape.getUseSpRect() : textShape.addNewUseSpRect());
    }

    /**
     * @return the transform, or null if unset
     */
    public XDDFTransform2D getTransform2D() {
        return XDDFTransform2D.of(textShape.getXfrm());
    }

    /**
     * @return the transform, creating it if necessary. The use-shape-rectangle
     *     marker is removed, because both are alternatives.
     */
    public XDDFTransform2D getOrCreateTransform2D() {
        if (textShape.isSetUseSpRect()) {
            textShape.unsetUseSpRect();
        }
        return XDDFTransform2D.of(textShape.isSetXfrm() ? textShape.getXfrm() : textShape.addNewXfrm());
    }

    public XDDFExtensionList getExtensionList() {
        return textShape.isSetExtLst() ? new XDDFExtensionList(textShape.getExtLst()) : null;
    }

    public XDDFExtensionList getOrCreateExtensionList() {
        return new XDDFExtensionList(textShape.isSetExtLst()
            ? textShape.getExtLst()
            : textShape.addNewExtLst());
    }
}
