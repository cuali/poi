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

import org.apache.poi.xddf.usermodel.legacy.XDDFLegacyConnectorNonVisual;
import org.apache.poi.xddf.usermodel.legacy.XDDFLegacyGraphicFrameNonVisual;
import org.apache.poi.xddf.usermodel.legacy.XDDFLegacyGroupShapeNonVisual;
import org.apache.poi.xddf.usermodel.legacy.XDDFLegacyPictureNonVisual;
import org.apache.poi.xddf.usermodel.legacy.XDDFLegacyShapeNonVisual;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertTrue;

import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlConnectorNonVisual;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlGraphicFrameNonVisual;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlGroupShapeNonVisual;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlPictureNonVisual;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlShapeNonVisual;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualConnectorProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualContentPartProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualDrawingShapeProps;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualGraphicFrameProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualGroupDrawingShapeProps;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualPictureProperties;

class TestXDDFNonVisualProperties {

    @Test
    void testDrawingShapeProperties() {
        CTNonVisualDrawingShapeProps ct = CTNonVisualDrawingShapeProps.Factory.newInstance();
        XDDFNonVisualDrawingShapeProperties props = XDDFNonVisualDrawingShapeProperties.of(ct);
        assertSame(ct, props.getXmlObject());

        assertNull(props.isTextBox());
        props.setTextBox(true);
        assertEquals(Boolean.TRUE, props.isTextBox());
        props.setTextBox(null);
        assertNull(props.isTextBox());

        assertNull(props.getExtensionList());
        assertNotNull(props.getOrCreateExtensionList());
        assertNotNull(props.getExtensionList());
    }

    @Test
    void testPictureProperties() {
        CTNonVisualPictureProperties ct = CTNonVisualPictureProperties.Factory.newInstance();
        XDDFNonVisualPictureProperties props = XDDFNonVisualPictureProperties.of(ct);

        assertNull(props.isPreferRelativeResize());
        props.setPreferRelativeResize(false);
        assertEquals(Boolean.FALSE, props.isPreferRelativeResize());
        props.setPreferRelativeResize(null);
        assertNull(props.isPreferRelativeResize());

        assertNotNull(props.getOrCreateExtensionList());
    }

    @Test
    void testConnection() {
        CTNonVisualConnectorProperties ct = CTNonVisualConnectorProperties.Factory.newInstance();
        XDDFNonVisualConnectorProperties props = XDDFNonVisualConnectorProperties.of(ct);

        assertNull(props.getStartConnection());
        assertNull(props.getEndConnection());

        XDDFConnection start = props.getOrCreateStartConnection();
        start.setId(42L);
        start.setIndex(3L);
        assertEquals(42L, props.getStartConnection().getId());
        assertEquals(3L, props.getStartConnection().getIndex());

        XDDFConnection end = props.getOrCreateEndConnection();
        end.setId(43L);
        end.setIndex(4L);
        assertEquals(43L, props.getEndConnection().getId());

        props.unsetStartConnection();
        props.unsetEndConnection();
        assertNull(props.getStartConnection());
        assertNull(props.getEndConnection());
    }

    @Test
    void testGroupAndGraphicFrameProperties() {
        XDDFNonVisualGroupDrawingShapeProperties group =
            XDDFNonVisualGroupDrawingShapeProperties.of(CTNonVisualGroupDrawingShapeProps.Factory.newInstance());
        assertNotNull(group.getOrCreateExtensionList());

        XDDFNonVisualGraphicFrameProperties frame =
            XDDFNonVisualGraphicFrameProperties.of(CTNonVisualGraphicFrameProperties.Factory.newInstance());
        assertNotNull(frame.getOrCreateExtensionList());
    }

    @Test
    void testContentPartProperties() {
        CTNonVisualContentPartProperties ct = CTNonVisualContentPartProperties.Factory.newInstance();
        XDDFNonVisualContentPartProperties props = XDDFNonVisualContentPartProperties.of(ct);

        assertNull(props.isComment());
        props.setComment(false);
        assertEquals(Boolean.FALSE, props.isComment());
        props.setComment(null);
        assertNull(props.isComment());

        assertNotNull(props.getOrCreateExtensionList());
    }

    @Test
    void testLegacyShapeNonVisual() {
        CTGvmlShapeNonVisual ct = CTGvmlShapeNonVisual.Factory.newInstance();
        ct.addNewCNvPr().setId(1);
        ct.getCNvPr().setName("shape 1");
        ct.addNewCNvSpPr();

        XDDFLegacyShapeNonVisual nv = XDDFLegacyShapeNonVisual.of(ct);
        assertSame(ct, nv.getXmlObject());
        assertEquals(1, nv.getNonVisualDrawingProperties().getId());
        assertEquals("shape 1", nv.getNonVisualDrawingProperties().getName());
        assertNotNull(nv.getNonVisualShapeProperties());

        nv.getOrCreateNonVisualShapeProperties().setTextBox(true);
        assertTrue(ct.getCNvSpPr().getTxBox());

        // wrapping doesn't create elements
        CTGvmlShapeNonVisual empty = CTGvmlShapeNonVisual.Factory.newInstance();
        assertNull(XDDFLegacyShapeNonVisual.of(empty).getNonVisualShapeProperties());
        assertNull(empty.getCNvSpPr());
        assertNotNull(XDDFLegacyShapeNonVisual.of(empty).getOrCreateNonVisualShapeProperties());
        assertNotNull(empty.getCNvSpPr());
    }

    @Test
    void testLegacyPictureNonVisual() {
        CTGvmlPictureNonVisual ct = CTGvmlPictureNonVisual.Factory.newInstance();
        ct.addNewCNvPr().setName("picture 1");
        XDDFLegacyPictureNonVisual nv = XDDFLegacyPictureNonVisual.of(ct);

        assertEquals("picture 1", nv.getNonVisualDrawingProperties().getName());
        assertNull(nv.getNonVisualPictureProps());
        assertNotNull(nv.getOrCreateNonVisualPictureProps());
        assertNotNull(ct.getCNvPicPr());
    }

    @Test
    void testLegacyConnectorNonVisual() {
        CTGvmlConnectorNonVisual ct = CTGvmlConnectorNonVisual.Factory.newInstance();
        ct.addNewCNvPr().setName("connector 1");
        XDDFLegacyConnectorNonVisual nv = XDDFLegacyConnectorNonVisual.of(ct);

        assertEquals("connector 1", nv.getNonVisualDrawingProperties().getName());
        assertNull(nv.getNonVisualConnectorProps());
        XDDFConnection start = nv.getOrCreateNonVisualConnectorProps().getOrCreateStartConnection();
        start.setId(7L);
        assertEquals(7L, ct.getCNvCxnSpPr().getStCxn().getId());
    }

    @Test
    void testLegacyGroupAndGraphicFrameNonVisual() {
        CTGvmlGroupShapeNonVisual group = CTGvmlGroupShapeNonVisual.Factory.newInstance();
        group.addNewCNvPr().setName("group");
        XDDFLegacyGroupShapeNonVisual groupNv = XDDFLegacyGroupShapeNonVisual.of(group);
        assertEquals("group", groupNv.getNonVisualDrawingProperties().getName());
        assertNotNull(groupNv.getOrCreateNonVisualGroupShapeProperties());

        CTGvmlGraphicFrameNonVisual frame = CTGvmlGraphicFrameNonVisual.Factory.newInstance();
        frame.addNewCNvPr().setName("frame");
        XDDFLegacyGraphicFrameNonVisual frameNv = XDDFLegacyGraphicFrameNonVisual.of(frame);
        assertEquals("frame", frameNv.getNonVisualDrawingProperties().getName());
        assertNotNull(frameNv.getOrCreateNonVisualGraphicFrameProps());
    }

    @Test
    void testLockingIsPreserved() {
        CTNonVisualDrawingShapeProps ct = CTNonVisualDrawingShapeProps.Factory.newInstance();
        ct.addNewSpLocks().setNoGrp(true);

        XDDFNonVisualDrawingShapeProperties props = XDDFNonVisualDrawingShapeProperties.of(ct);
        props.setTextBox(true);
        props.getOrCreateExtensionList();

        // the locking element is not touched by the wrapper
        assertTrue(ct.isSetSpLocks());
        assertTrue(ct.getSpLocks().getNoGrp());

        props.setTextBox(null);
        assertTrue(ct.isSetSpLocks());
        assertFalse(ct.getSpLocks().getNoMove());
    }
}
