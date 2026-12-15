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

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTColorMappingOverride;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPositiveFixedPercentage;

class TestXDDFMisc {

    @Test
    void testColorMappingOverride() {
        XDDFColorMappingOverride override =
            XDDFColorMappingOverride.of(CTColorMappingOverride.Factory.newInstance());
        assertFalse(override.isSetOverrideColorMapping());
        assertNull(override.getOverrideColorMapping());

        XDDFColorMapping mapping = override.getOrCreateOverrideColorMapping();
        mapping.setAccent1(ColorSchemeIndex.ACCENT_2);
        assertEquals(ColorSchemeIndex.ACCENT_2, mapping.getAccent1());
        assertTrue(override.isSetOverrideColorMapping());

        assertFalse(override.isSetMasterColorMapping());
        override.getXmlObject().addNewMasterClrMapping();
        assertTrue(override.isSetMasterColorMapping());
        override.unsetMasterColorMapping();
        assertFalse(override.isSetMasterColorMapping());
    }

    @Test
    void testPositiveFixedPercentage() {
        XDDFPositiveFixedPercentage percentage =
            XDDFPositiveFixedPercentage.of(CTPositiveFixedPercentage.Factory.newInstance());
        percentage.setValue(0.42);
        assertEquals(0.42, percentage.getValue(), 0.00001);
        assertNotNull(percentage.getXmlObject());
    }
    @Test
    void testColorTransforms() {
        XDDFColor color = XDDFColor.from(new byte[]{1, 2, 3});
        assertTrue(color.getTransforms().isEmpty());
        assertNull(color.getTransform(ColorTransformType.TINT));

        XDDFColorTransform tint = color.addTransform(ColorTransformType.TINT);
        assertEquals(ColorTransformType.TINT, tint.getType());
        tint.setPercentValue(45.0);
        assertEquals(45.0, tint.getPercentValue(), 0);
        assertEquals(45000, tint.getValue());
        // the transform is written into the underlying xml
        assertTrue(color.getColorContainer().getSrgbClr().xmlText().contains("tint val=\"45000\""));

        XDDFColorTransform hue = color.addTransform(ColorTransformType.HUE);
        hue.setAngleValue(90.0);
        assertEquals(90.0, hue.getAngleValue(), 0);
        assertEquals(5_400_000, hue.getValue());

        XDDFColorTransform alpha = color.addTransform(ColorTransformType.ALPHA);
        alpha.setPercentValue(80.0);
        assertEquals(3, color.getTransforms().size());

        color.removeTransform(ColorTransformType.TINT);
        assertEquals(2, color.getTransforms().size());
        assertNull(color.getTransform(ColorTransformType.TINT));

        color.clearTransforms();
        assertTrue(color.getTransforms().isEmpty());
    }

    @Test
    void testColorToAWT() {
        assertEquals(new java.awt.Color(1, 2, 3), XDDFColor.from(new byte[]{1, 2, 3}).getAWTColor());
        assertNotNull(XDDFColor.from(PresetColor.RED).getAWTColor());
        // a scheme color needs a resolver
        assertNull(XDDFColor.from(SchemeColor.ACCENT_1).getAWTColor());
        assertEquals(java.awt.Color.BLUE,
            XDDFColor.from(SchemeColor.ACCENT_1).getAWTColor(
                scheme -> XDDFColor.from(PresetColor.BLUE)));
    }
}
