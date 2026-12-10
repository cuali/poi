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
import org.apache.poi.xddf.usermodel.XDDFPictureFillProperties;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.XDDFShapeStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlPicture;

/**
 * A legacy (VML-compatible) drawing picture.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLegacyPicture {
    private final CTGvmlPicture picture;

    @Internal
    public XDDFLegacyPicture(CTGvmlPicture picture) {
        this.picture = picture;
    }

    @Internal
    public static XDDFLegacyPicture of(CTGvmlPicture picture) {
        return picture == null ? null : new XDDFLegacyPicture(picture);
    }

    @Internal
    public static XDDFLegacyPicture of(XmlObject object) {
        return object instanceof CTGvmlPicture picture ? new XDDFLegacyPicture(picture) : null;
    }

    @Internal
    public CTGvmlPicture getXmlObject() {
        return picture;
    }

    public XDDFLegacyPictureNonVisual getNonVisualPictureProperties() {
        return XDDFLegacyPictureNonVisual.of(picture.getNvPicPr());
    }

    /**
     * @return the picture fill properties, or null if unset
     */
    public XDDFPictureFillProperties getPictureFillProperties() {
        return XDDFPictureFillProperties.of(picture.getBlipFill());
    }

    /**
     * @return the picture fill properties, creating them if necessary
     */
    public XDDFPictureFillProperties getOrCreatePictureFillProperties() {
        return XDDFPictureFillProperties.of(
            picture.getBlipFill() == null ? picture.addNewBlipFill() : picture.getBlipFill());
    }

    /**
     * @return the shape properties, or null if unset
     */
    public XDDFShapeProperties getShapeProperties() {
        return picture.getSpPr() == null ? null : new XDDFShapeProperties(picture.getSpPr());
    }

    /**
     * @return the shape properties, creating them if necessary
     */
    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(picture.getSpPr() == null ? picture.addNewSpPr() : picture.getSpPr());
    }

    /**
     * @return the shape style, or null if unset
     */
    public XDDFShapeStyle getShapeStyle() {
        return XDDFShapeStyle.of(picture.getStyle());
    }

    /**
     * @return the shape style, creating it if necessary
     */
    public XDDFShapeStyle getOrCreateShapeStyle() {
        return XDDFShapeStyle.of(picture.isSetStyle() ? picture.getStyle() : picture.addNewStyle());
    }

    public void unsetShapeStyle() {
        if (picture.isSetStyle()) {
            picture.unsetStyle();
        }
    }

    public XDDFExtensionList getExtensionList() {
        return picture.isSetExtLst() ? new XDDFExtensionList(picture.getExtLst()) : null;
    }
}
