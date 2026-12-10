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
import org.apache.poi.xddf.usermodel.XDDFGraphicalObject;
import org.apache.poi.xddf.usermodel.XDDFTransform2D;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlGraphicalObjectFrame;

/**
 * A legacy (VML-compatible) graphic frame, holding a graphical object.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLegacyGraphicalObjectFrame {
    private final CTGvmlGraphicalObjectFrame frame;

    @Internal
    public XDDFLegacyGraphicalObjectFrame(CTGvmlGraphicalObjectFrame frame) {
        this.frame = frame;
    }

    @Internal
    public static XDDFLegacyGraphicalObjectFrame of(CTGvmlGraphicalObjectFrame frame) {
        return frame == null ? null : new XDDFLegacyGraphicalObjectFrame(frame);
    }

    @Internal
    public static XDDFLegacyGraphicalObjectFrame of(XmlObject object) {
        return object instanceof CTGvmlGraphicalObjectFrame frame
            ? new XDDFLegacyGraphicalObjectFrame(frame)
            : null;
    }

    @Internal
    public CTGvmlGraphicalObjectFrame getXmlObject() {
        return frame;
    }

    public XDDFLegacyGraphicFrameNonVisual getNonVisualGraphicFrameProperties() {
        return XDDFLegacyGraphicFrameNonVisual.of(frame.getNvGraphicFramePr());
    }

    /**
     * @return the graphical object, or null if unset
     */
    public XDDFGraphicalObject getGraphicalObject() {
        return XDDFGraphicalObject.of(frame.getGraphic());
    }

    /**
     * @return the graphical object, creating it if necessary
     */
    public XDDFGraphicalObject getOrCreateGraphicalObject() {
        return XDDFGraphicalObject.of(frame.getGraphic() == null ? frame.addNewGraphic() : frame.getGraphic());
    }

    /**
     * @return the transform, or null if unset
     */
    public XDDFTransform2D getTransform2D() {
        return XDDFTransform2D.of(frame.getXfrm());
    }

    /**
     * @return the transform, creating it if necessary
     */
    public XDDFTransform2D getOrCreateTransform2D() {
        return XDDFTransform2D.of(frame.getXfrm() == null ? frame.addNewXfrm() : frame.getXfrm());
    }

    public XDDFExtensionList getExtensionList() {
        return frame.isSetExtLst() ? new XDDFExtensionList(frame.getExtLst()) : null;
    }

    public XDDFExtensionList getOrCreateExtensionList() {
        return new XDDFExtensionList(frame.isSetExtLst() ? frame.getExtLst() : frame.addNewExtLst());
    }
}
