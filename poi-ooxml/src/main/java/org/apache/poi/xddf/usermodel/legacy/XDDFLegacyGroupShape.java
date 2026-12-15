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

import java.util.Arrays;
import java.util.List;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.apache.poi.xddf.usermodel.XDDFExtensionList;
import org.apache.poi.xddf.usermodel.XDDFGroupShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlGroupShape;

/**
 * A legacy (VML-compatible) group shape, holding a choice of shapes,
 * connectors, pictures, graphic frames, text shapes and nested group shapes.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLegacyGroupShape {
    private final CTGvmlGroupShape group;

    @Internal
    public XDDFLegacyGroupShape(CTGvmlGroupShape group) {
        this.group = group;
    }

    @Internal
    public static XDDFLegacyGroupShape of(CTGvmlGroupShape group) {
        return group == null ? null : new XDDFLegacyGroupShape(group);
    }

    @Internal
    public static XDDFLegacyGroupShape of(XmlObject object) {
        return object instanceof CTGvmlGroupShape group ? new XDDFLegacyGroupShape(group) : null;
    }

    @Internal
    public CTGvmlGroupShape getXmlObject() {
        return group;
    }

    public XDDFLegacyGroupShapeNonVisual getNonVisualGroupShapeProperties() {
        return XDDFLegacyGroupShapeNonVisual.of(group.getNvGrpSpPr());
    }

    /**
     * @return the group shape properties, or null if unset
     */
    public XDDFGroupShapeProperties getGroupShapeProperties() {
        return group.getGrpSpPr() == null ? null : new XDDFGroupShapeProperties(group.getGrpSpPr());
    }

    /**
     * @return the group shape properties, creating them if necessary
     */
    public XDDFGroupShapeProperties getOrCreateGroupShapeProperties() {
        return new XDDFGroupShapeProperties(
            group.getGrpSpPr() == null ? group.addNewGrpSpPr() : group.getGrpSpPr());
    }

    public List<XDDFLegacyShape> getShapes() {
        return Arrays.stream(group.getSpArray()).map(XDDFLegacyShape::of).toList();
    }

    public XDDFLegacyShape addNewShape() {
        return XDDFLegacyShape.of(group.addNewSp());
    }

    public List<XDDFLegacyConnector> getConnectors() {
        return Arrays.stream(group.getCxnSpArray()).map(XDDFLegacyConnector::of).toList();
    }

    public XDDFLegacyConnector addNewConnector() {
        return XDDFLegacyConnector.of(group.addNewCxnSp());
    }

    public List<XDDFLegacyPicture> getPictures() {
        return Arrays.stream(group.getPicArray()).map(XDDFLegacyPicture::of).toList();
    }

    public XDDFLegacyPicture addNewPicture() {
        return XDDFLegacyPicture.of(group.addNewPic());
    }

    public List<XDDFLegacyGraphicalObjectFrame> getGraphicFrames() {
        return Arrays.stream(group.getGraphicFrameArray()).map(XDDFLegacyGraphicalObjectFrame::of).toList();
    }

    public XDDFLegacyGraphicalObjectFrame addNewGraphicFrame() {
        return XDDFLegacyGraphicalObjectFrame.of(group.addNewGraphicFrame());
    }

    public List<XDDFLegacyGroupShape> getGroupShapes() {
        return Arrays.stream(group.getGrpSpArray()).map(XDDFLegacyGroupShape::of).toList();
    }

    public XDDFLegacyGroupShape addNewGroupShape() {
        return XDDFLegacyGroupShape.of(group.addNewGrpSp());
    }

    public List<XDDFLegacyTextShape> getTextShapes() {
        return Arrays.stream(group.getTxSpArray()).map(XDDFLegacyTextShape::of).toList();
    }

    public XDDFLegacyTextShape addNewTextShape() {
        return XDDFLegacyTextShape.of(group.addNewTxSp());
    }

    public XDDFExtensionList getExtensionList() {
        return group.isSetExtLst() ? new XDDFExtensionList(group.getExtLst()) : null;
    }
}
