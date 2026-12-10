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

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;

import org.apache.poi.xddf.usermodel.PresetColor;
import org.apache.poi.xddf.usermodel.XDDFColor;
import org.apache.poi.xddf.usermodel.XDDFSolidFillProperties;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlConnector;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlGraphicalObjectFrame;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlGroupShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlPicture;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlTextShape;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlUseShapeRectangle;

class TestXDDFLegacyDrawingModel {

    @Test
    void testShape() {
        CTGvmlShape ct = CTGvmlShape.Factory.newInstance();
        ct.addNewNvSpPr().addNewCNvPr().setName("shape");
        ct.addNewSpPr();
        XDDFLegacyShape shape = XDDFLegacyShape.of(ct);

        assertSame(ct, shape.getXmlObject());
        assertEquals("shape", shape.getNonVisualShapeProperties().getNonVisualDrawingProperties().getName());
        assertNotNull(shape.getShapeProperties());
        assertNull(shape.getShapeStyle());
        assertNull(shape.getTextShape());

        shape.getShapeProperties().setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(PresetColor.RED)));
        assertInstanceOf(XDDFSolidFillProperties.class, shape.getShapeProperties().getFillProperties());

        assertNotNull(shape.getOrCreateShapeStyle());
        assertNotNull(shape.getShapeStyle());
        shape.unsetShapeStyle();
        assertNull(shape.getShapeStyle());

        XDDFLegacyTextShape text = shape.getOrCreateTextShape();
        assertNotNull(text);
        assertSame(text.getXmlObject(), shape.getTextShape().getXmlObject());
        shape.unsetTextShape();
        assertNull(shape.getTextShape());
    }

    @Test
    void testPictureAndConnector() {
        CTGvmlPicture pic = CTGvmlPicture.Factory.newInstance();
        pic.addNewNvPicPr().addNewCNvPr().setName("picture");
        pic.addNewBlipFill();
        pic.addNewSpPr();
        XDDFLegacyPicture picture = XDDFLegacyPicture.of(pic);
        assertEquals("picture", picture.getNonVisualPictureProperties().getNonVisualDrawingProperties().getName());
        assertNotNull(picture.getPictureFillProperties());
        assertNotNull(picture.getShapeProperties());

        CTGvmlConnector cxn = CTGvmlConnector.Factory.newInstance();
        cxn.addNewNvCxnSpPr().addNewCNvPr().setName("connector");
        cxn.addNewSpPr();
        XDDFLegacyConnector connector = XDDFLegacyConnector.of(cxn);
        assertEquals("connector", connector.getNonVisualConnectorProperties().getNonVisualDrawingProperties().getName());
        assertNotNull(connector.getShapeProperties());
        assertNotNull(connector.getOrCreateShapeStyle());
    }

    @Test
    void testGroupShape() {
        CTGvmlGroupShape ct = CTGvmlGroupShape.Factory.newInstance();
        ct.addNewNvGrpSpPr().addNewCNvPr().setName("group");
        ct.addNewGrpSpPr();
        XDDFLegacyGroupShape group = XDDFLegacyGroupShape.of(ct);

        assertEquals("group", group.getNonVisualGroupShapeProperties().getNonVisualDrawingProperties().getName());
        assertNotNull(group.getGroupShapeProperties());

        group.addNewShape();
        group.addNewConnector();
        group.addNewPicture();
        group.addNewGraphicFrame();
        group.addNewGroupShape();
        group.addNewTextShape();

        assertEquals(1, group.getShapes().size());
        assertEquals(1, group.getConnectors().size());
        assertEquals(1, group.getPictures().size());
        assertEquals(1, group.getGraphicFrames().size());
        assertEquals(1, group.getGroupShapes().size());
        assertEquals(1, group.getTextShapes().size());
    }

    @Test
    void testGraphicalObjectFrame() {
        CTGvmlGraphicalObjectFrame ct = CTGvmlGraphicalObjectFrame.Factory.newInstance();
        ct.addNewNvGraphicFramePr().addNewCNvPr().setName("frame");
        ct.addNewGraphic();
        ct.addNewXfrm();
        XDDFLegacyGraphicalObjectFrame frame = XDDFLegacyGraphicalObjectFrame.of(ct);

        assertEquals("frame", frame.getNonVisualGraphicFrameProperties().getNonVisualDrawingProperties().getName());
        assertNotNull(frame.getGraphicalObject());
        assertNotNull(frame.getTransform2D());
    }

    @Test
    void testTextShape() {
        CTGvmlTextShape ct = CTGvmlTextShape.Factory.newInstance();
        XDDFLegacyTextShape text = XDDFLegacyTextShape.of(ct);

        assertNull(text.getTextBody());
        assertNotNull(text.getOrCreateTextBody());
        assertNotNull(text.getTextBody());

        assertNull(text.getUseShapeRectangle());
        assertNull(text.getTransform2D());
        assertNotNull(text.getOrCreateUseShapeRectangle());
        assertNotNull(ct.getUseSpRect());

        // useSpRect and xfrm are alternatives
        assertNotNull(text.getOrCreateTransform2D());
        assertNull(ct.getUseSpRect());
        assertNotNull(ct.getXfrm());

        assertNotNull(text.getOrCreateUseShapeRectangle());
        assertNull(ct.getXfrm());
    }

    @Test
    void testUseShapeRectangle() {
        CTGvmlUseShapeRectangle ct = CTGvmlUseShapeRectangle.Factory.newInstance();
        XDDFLegacyUseShapeRectangle rectangle = XDDFLegacyUseShapeRectangle.of(ct);
        assertSame(ct, rectangle.getXmlObject());
    }
}
