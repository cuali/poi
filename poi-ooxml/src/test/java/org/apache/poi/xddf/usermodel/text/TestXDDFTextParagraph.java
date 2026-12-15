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
package org.apache.poi.xddf.usermodel.text;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.awt.Color;
import java.io.IOException;
import java.io.InputStream;

import java.util.Optional;
import java.util.concurrent.atomic.AtomicInteger;
import java.util.function.Function;
import java.util.function.Predicate;

import org.apache.poi.POIDataSamples;
import org.apache.poi.xddf.usermodel.XDDFColor;
import org.apache.poi.xddf.usermodel.XDDFLineProperties;
import org.apache.poi.xddf.usermodel.XDDFSolidFillProperties;
import org.apache.poi.xslf.usermodel.XMLSlideShow;
import org.apache.poi.xslf.usermodel.XSLFShape;
import org.apache.poi.xslf.usermodel.XSLFTextParagraph;
import org.apache.poi.xslf.usermodel.XSLFTextShape;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBody;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextListStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraph;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraphProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.STTextAlignType;

class TestXDDFTextParagraph {

    private interface ParagraphTest {
        void run(XDDFTextParagraph paragraph, CTTextParagraphProperties pPr);
    }

    private static void onNewParagraph(ParagraphTest test) throws IOException {
        try (XMLSlideShow ppt = new XMLSlideShow()) {
            XSLFTextShape shape = ppt.createSlide().createAutoShape();
            XSLFTextParagraph paragraph = shape.addNewTextParagraph();
            test.run(paragraph, paragraph.getXmlObject().getPPr());
        }
    }

    @Test
    void testRawIndentLevel() throws IOException {
        onNewParagraph((p, pPr) -> {
            // raw level 0 is a valid level and is not treated as unset
            p.setIndentLevel(0);
            assertEquals(0, p.getIndentLevel());
            assertEquals(1, p.getIndentationLevel());
            assertEquals(0, pPr.getLvl());

            p.setIndentLevel(2);
            assertEquals(2, p.getIndentLevel());
            assertEquals(3, p.getIndentationLevel());
            assertEquals(2, pPr.getLvl());

            p.setIndentLevel(8);
            assertEquals(8, p.getIndentLevel());
            assertEquals(8, pPr.getLvl());

            assertThrows(IllegalArgumentException.class, () -> p.setIndentLevel(-1));
            assertThrows(IllegalArgumentException.class, () -> p.setIndentLevel(9));

            // the 1-based XDDF level is unset with null
            p.setIndentationLevel(null);
            assertEquals(0, p.getIndentLevel());
            assertEquals(0, p.getIndentationLevel());
        });
    }

    @Test
    void testMarginUnsetVsZero() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());
        XDDFTextParagraph p = new XDDFTextParagraph(CTTextParagraph.Factory.newInstance(), body);

        // an unset margin is distinguishable from an explicit zero margin
        assertNull(p.getMarginLeft());
        assertNull(p.getMarginRight());

        p.setMarginLeft(0.0);
        assertEquals(0.0, p.getMarginLeft(), 0);
        p.setMarginRight(0.0);
        assertEquals(0.0, p.getMarginRight(), 0);

        p.setMarginLeft(12.5);
        assertEquals(12.5, p.getMarginLeft(), 0);

        p.setMarginLeft(null);
        assertNull(p.getMarginLeft());
        p.setMarginRight(null);
        assertNull(p.getMarginRight());
    }

    @Test
    void testExplicitSpaceBeforeAndAfter() throws IOException {
        onNewParagraph((p, pPr) -> {
            p.setSpaceBeforePoints(12.5);
            assertEquals(1250, pPr.getSpcBef().getSpcPts().getVal());
            assertEquals(12.5, p.getSpaceBeforePoints(), 0);

            p.setSpaceBeforePercent(150.0);
            assertEquals(150_000, pPr.getSpcBef().getSpcPct().getVal());
            assertNull(p.getSpaceBeforePoints());

            p.setSpaceAfterPoints(3.0);
            assertEquals(300, pPr.getSpcAft().getSpcPts().getVal());
            assertEquals(3.0, p.getSpaceAfterPoints(), 0);

            p.setSpaceAfterPercent(75.0);
            assertEquals(75_000, pPr.getSpcAft().getSpcPct().getVal());
            assertNull(p.getSpaceAfterPoints());

            p.setSpaceBeforePoints(null);
            p.setSpaceAfterPercent(null);
            assertNull(pPr.getSpcBef());
            assertNull(pPr.getSpcAft());
        });
    }

    @Test
    void testExplicitLineSpacing() throws IOException {
        onNewParagraph((p, pPr) -> {
            p.setLineSpacingPoints(24.0);
            assertEquals(2400, pPr.getLnSpc().getSpcPts().getVal());

            p.setLineSpacingPercent(120.0);
            assertEquals(120_000, pPr.getLnSpc().getSpcPct().getVal());

            p.setLineSpacingPoints(null);
            assertNull(pPr.getLnSpc());
        });
    }

    @Test
    void testLineSpacingPercentWithAutoFitReduction() throws IOException {
        onNewParagraph((p, pPr) -> {
            XDDFBodyProperties bodyProps = p.getParentBody().getBodyProperties();
            bodyProps.setAutoFit(new XDDFNormalAutoFit());
            ((XDDFNormalAutoFit) bodyProps.getAutoFit()).setLineSpaceReduction(20_000);

            p.setLineSpacingPercent(120.0);
            // the reduction is applied exactly once: 120% * (1 - 20000/100000)
            assertEquals(96.0, p.getLineSpacing(), 0);
        });
    }

    @Test
    void testFontAccessWithoutBodyProperties() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());
        XDDFTextParagraph p = new XDDFTextParagraph(CTTextParagraph.Factory.newInstance(), body);
        XDDFTextRun run = p.appendRegularRun("x");

        // the text body has no bodyPr element - the default autofit values are used
        assertEquals(11.0, run.getFontSize(), 0);

        p.setLineSpacingPercent(120.0);
        assertEquals(120.0, p.getLineSpacing(), 0);
    }

    @Test
    void testCharacterSpacingNullWhenUnset() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());
        XDDFTextParagraph p = new XDDFTextParagraph(CTTextParagraph.Factory.newInstance(), body);
        XDDFTextRun run = p.appendRegularRun("x");

        // follows the null-when-unset convention of the other optional run properties
        assertNull(run.getCharacterSpacing());
        run.setCharacterSpacing(3.0);
        assertEquals(3.0, run.getCharacterSpacing(), 0);
        run.setCharacterSpacing(null);
        assertNull(run.getCharacterSpacing());
    }

    @Test
    void testSetTextWithoutRunProperties() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());
        CTTextParagraph ctParagraph = CTTextParagraph.Factory.newInstance();
        ctParagraph.addNewR().setT("hi");
        XDDFTextParagraph p = new XDDFTextParagraph(ctParagraph, body);

        // the last run has no rPr and the paragraph has no default run properties
        p.setText("bye");

        assertEquals("bye", p.getText());
    }

    @Test
    void testWrappingDoesNotModifyParagraph() throws IOException {
        // bug: the constructor created defRPr and endParaRPr while wrapping existing paragraphs
        POIDataSamples pds = POIDataSamples.getSlideShowInstance();
        try (InputStream is = pds.openResourceAsStream("bug63290.pptx");
             XMLSlideShow ppt = new XMLSlideShow(is)) {
            int wrapped = 0;
            for (XSLFShape shape : ppt.getSlides().get(0).getShapes()) {
                if (!(shape instanceof XSLFTextShape textShape)) {
                    continue;
                }
                XDDFTextBody body = textShape.getTextBody();
                for (XDDFTextParagraph paragraph : body.getParagraphs()) {
                    CTTextParagraph ctParagraph = paragraph.getXmlObject();
                    String before = ctParagraph.xmlText();
                    new XDDFTextParagraph(ctParagraph, body);
                    assertEquals(before, ctParagraph.xmlText());
                    wrapped++;
                }
            }
            assertTrue(wrapped > 0);
        }
    }

    @Test
    void testSetBulletStyleWithCurrentObject() throws IOException {
        onNewParagraph((p, pPr) -> {
            XDDFParagraphBulletProperties bullet = p.getOrCreateBulletProperties();
            bullet.setBulletStyle(new XDDFBulletStyleCharacter("\u2022"));
            // resetting with the currently attached object must not throw
            bullet.setBulletStyle(bullet.getBulletStyle());
            assertEquals("\u2022", ((XDDFBulletStyleCharacter) bullet.getBulletStyle()).getCharacter());
        });
    }

    @Test
    void testBulletFontColor() throws IOException {
        onNewParagraph((p, pPr) -> {
            p.setBulletFontColor(new Color(255, 127, 0, 42));
            assertArrayEquals(new byte[]{(byte) 255, 127, 0}, pPr.getBuClr().getSrgbClr().getVal());
            assertEquals(16471, pPr.getBuClr().getSrgbClr().getAlphaArray(0).getVal());

            // an opaque color has no alpha transform
            p.setBulletFontColor(Color.RED);
            assertArrayEquals(new byte[]{(byte) 255, 0, 0}, pPr.getBuClr().getSrgbClr().getVal());
            assertEquals(0, pPr.getBuClr().getSrgbClr().sizeOfAlphaArray());

            p.setBulletFontColor(null);
            assertNull(pPr.getBuClr());
        });
    }
    @Test
    void testGetTextWithAutoNumberAndCharacterSubItems() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());

        XDDFTextParagraph p1 = body.addNewParagraph();
        p1.getOrCreateBulletProperties().getOrCreateAutoNumbered().setStartAt(1);
        p1.appendRegularRun("one");

        XDDFTextParagraph p2 = body.addNewParagraph();
        p2.setIndentationLevel(2);
        p2.getOrCreateBulletProperties().setBulletStyle(new XDDFBulletStyleCharacter("\u2022"));
        p2.appendRegularRun("sub");

        // must not throw a ClassCastException because of the character bullet
        // at a deeper level than the auto-numbered paragraph
        String text = body.getText();
        assertTrue(text.contains("one"));
        assertTrue(text.contains("sub"));
    }

    @Test
    void testGetOrCreateAutoNumberedReplacesOtherBulletStyles() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());
        XDDFTextParagraph p = body.addNewParagraph();
        CTTextParagraphProperties pPr = p.getXmlObject().addNewPPr();

        XDDFParagraphBulletProperties bullet = p.getOrCreateBulletProperties();
        bullet.setBulletStyle(new XDDFBulletStyleCharacter("\u25aa"));
        assertTrue(pPr.isSetBuChar());

        XDDFBulletStyleAutoNumbered auto = bullet.getOrCreateAutoNumbered();
        assertFalse(pPr.isSetBuChar());
        assertEquals(AutonumberScheme.ARABIC_PLAIN, auto.getType());

        // the type attribute is required, so a null value is ignored
        auto.setType(null);
        assertEquals(AutonumberScheme.ARABIC_PLAIN, auto.getType());
    }

    @Test
    void testBodyPropertiesExtendedAttributes() throws IOException {
        onNewParagraph((p, pPr) -> {
            XDDFBodyProperties bodyProps = p.getParentBody().getBodyProperties();

            bodyProps.setTextRotation(45.0);
            assertEquals(45.0, bodyProps.getTextRotation(), 0);
            bodyProps.setTextRotation(null);
            assertNull(bodyProps.getTextRotation());

            bodyProps.setColumnCount(2);
            assertEquals(2, bodyProps.getColumnCount());
            assertThrows(IllegalArgumentException.class, () -> bodyProps.setColumnCount(17));
            bodyProps.setColumnCount(null);
            assertNull(bodyProps.getColumnCount());

            bodyProps.setColumnSpacing(12.5);
            assertEquals(12.5, bodyProps.getColumnSpacing(), 0);
            bodyProps.setColumnSpacing(null);
            assertNull(bodyProps.getColumnSpacing());

            bodyProps.setUpright(true);
            assertEquals(Boolean.TRUE, bodyProps.isUpright());
            bodyProps.setUpright(null);
            assertNull(bodyProps.isUpright());

            assertNotNull(bodyProps.getOrCreateScene3D());
            assertEquals(bodyProps.getScene3D().getXmlObject(), p.getParentBody().getXmlObject().getBodyPr().getScene3D());

            assertNotNull(bodyProps.getOrCreateShape3D());
            bodyProps.getOrCreateFlatText().setZ(100L);
            assertEquals(100L, bodyProps.getFlatText().getZ());
            // flatTx and sp3d are alternatives
            assertNull(bodyProps.getShape3D());
        });
    }

    @Test
    void testFieldAccessors() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());
        XDDFTextParagraph p = body.addNewParagraph();

        XDDFTextRun fld = p.appendField("{00000000-0000-0000-0000-000000000000}", "slidenum", "1");
        assertTrue(fld.isField());
        assertEquals("{00000000-0000-0000-0000-000000000000}", fld.getFieldId());
        assertEquals("slidenum", fld.getRawFieldType());

        XDDFTextRun run = p.appendRegularRun("x");
        assertFalse(run.isField());
        assertNull(run.getFieldId());
        assertNull(run.getRawFieldType());
    }

    @Test
    void testBaselineAccessors() {
        XDDFTextBody body = new XDDFTextBody(null, CTTextBody.Factory.newInstance());
        XDDFTextParagraph p = body.addNewParagraph();
        XDDFTextRun run = p.appendRegularRun("x");

        assertNull(run.getBaseline());
        run.setBaseline(30.0);
        assertEquals(30.0, run.getBaseline(), 0);
        assertTrue(run.isSuperscript());
        run.setBaseline(-25.0);
        assertEquals(-25.0, run.getBaseline(), 0);
        assertTrue(run.isSubscript());
    }

    @Test
    void testUnderlineLineAndFill() {
        XDDFRunProperties props = new XDDFRunProperties();

        assertNull(props.isUnderlineLineFollowText());
        props.setUnderlineLineFollowText(true);
        assertEquals(Boolean.TRUE, props.isUnderlineLineFollowText());

        props.setUnderlineLineProperties(new XDDFLineProperties());
        assertEquals(Boolean.FALSE, props.isUnderlineLineFollowText());
        assertNotNull(props.getUnderlineLineProperties());

        assertNull(props.isUnderlineFillFollowText());
        props.setUnderlineFillFollowText(true);
        assertEquals(Boolean.TRUE, props.isUnderlineFillFollowText());

        props.setUnderlineFillProperties(new XDDFSolidFillProperties(XDDFColor.from(new byte[]{1, 2, 3})));
        assertEquals(Boolean.FALSE, props.isUnderlineFillFollowText());
        assertInstanceOf(XDDFSolidFillProperties.class, props.getUnderlineFillProperties());
    }

    @Test
    void testPresetTextShapeAdjustValues() throws IOException {
        onNewParagraph((p, pPr) -> {
            XDDFBodyProperties bodyProps = p.getParentBody().getBodyProperties();
            assertNull(bodyProps.getPresetTextShape());

            XDDFPresetTextShape preset = new XDDFPresetTextShape(TextShapeType.TEXT_WAVE_1);
            preset.addAdjustValue().setName("adj");
            preset.addAdjustValue().setFormula("val 5000");
            bodyProps.setPresetTextShape(preset);

            XDDFPresetTextShape read = bodyProps.getPresetTextShape();
            assertEquals(TextShapeType.TEXT_WAVE_1, read.getTextShape());
            assertEquals(2, read.getAdjustValues().size());
            assertEquals("adj", read.getAdjustValue(0).getName());

            read.removeAdjustValue(0);
            assertEquals(1, bodyProps.getPresetTextShape().getAdjustValues().size());
        });
    }

    @Test
    void testExactLevelAndDefaultFallbackInListStyle() {
        CTTextBody body = CTTextBody.Factory.newInstance();
        body.addNewBodyPr();
        CTTextListStyle listStyle = body.addNewLstStyle();
        CTTextParagraphProperties lvl2 = listStyle.addNewLvl2PPr();
        lvl2.setAlgn(STTextAlignType.R);
        lvl2.addNewDefRPr().setSz(2000);
        CTTextParagraphProperties defPPr = listStyle.addNewDefPPr();
        defPPr.setAlgn(STTextAlignType.CTR);
        defPPr.addNewDefRPr().setSz(1200);

        XDDFTextBody textBody = new XDDFTextBody(null, body);
        XDDFTextParagraph para = textBody.addNewParagraph();
        XDDFTextRun run = para.appendRegularRun("test");

        // level 2 is defined directly
        para.setIndentationLevel(2);
        assertEquals(TextAlignment.RIGHT, para.getTextAlignment());
        assertEquals(20.0, run.getFontSize(), 0);

        // the levels are independent definitions, only the default paragraph
        // properties are inherited
        para.setIndentationLevel(5);
        assertEquals(TextAlignment.CENTER, para.getTextAlignment());
        assertEquals(12.0, run.getFontSize(), 0);
    }

    @Test
    void testLowerLevelDoesNotShadowParentContainer() {
        TextContainer parent = createParentContainer();
        CTTextBody body = CTTextBody.Factory.newInstance();
        body.addNewBodyPr();
        body.addNewLstStyle().addNewLvl1PPr().setAlgn(STTextAlignType.CTR);

        XDDFTextBody textBody = new XDDFTextBody(parent, body);
        XDDFTextParagraph para = textBody.addNewParagraph();
        para.setIndentationLevel(4);

        // lvl1 doesn't leak into level 4, the parent container is asked instead
        assertEquals(TextAlignment.JUSTIFIED, para.getTextAlignment());
    }

    @Test
    void testDefaultParagraphPropertiesBeforeParentContainer() {
        TextContainer parent = createParentContainer();
        CTTextBody body = CTTextBody.Factory.newInstance();
        body.addNewBodyPr();
        body.addNewLstStyle().addNewDefPPr().setAlgn(STTextAlignType.CTR);

        XDDFTextBody textBody = new XDDFTextBody(parent, body);
        XDDFTextParagraph para = textBody.addNewParagraph();
        para.setIndentationLevel(4);

        // the default paragraph properties are nearer than the parent container
        assertEquals(TextAlignment.CENTER, para.getTextAlignment());
    }

    private static TextContainer createParentContainer() {
        return new TextContainer() {
            @Override
            public <R> Optional<R> findDefinedParagraphProperty(Predicate<CTTextParagraphProperties> isSet,
                    Function<CTTextParagraphProperties, R> getter, int level) {
                CTTextParagraphProperties props = CTTextParagraphProperties.Factory.newInstance();
                props.setAlgn(STTextAlignType.JUST);
                return isSet.test(props) ? Optional.ofNullable(getter.apply(props)) : Optional.empty();
            }

            @Override
            public <R> Optional<R> findDefinedRunProperty(Predicate<CTTextCharacterProperties> isSet,
                    Function<CTTextCharacterProperties, R> getter, int level) {
                return Optional.empty();
            }
        };
    }

    @Test
    void testDefaultParagraphFallbackInListStyle() {
        CTTextBody body = CTTextBody.Factory.newInstance();
        body.addNewBodyPr();
        CTTextListStyle listStyle = body.addNewLstStyle();
        listStyle.addNewDefPPr().setAlgn(STTextAlignType.CTR);

        XDDFTextBody textBody = new XDDFTextBody(null, body);
        XDDFTextParagraph para = textBody.addNewParagraph();
        para.setIndentationLevel(9);

        assertEquals(TextAlignment.CENTER, para.getTextAlignment());
    }

    @Test
    void testParentContainerReceivesLevel() {
        AtomicInteger levelSeen = new AtomicInteger();
        TextContainer parent = new TextContainer() {
            @Override
            public <R> Optional<R> findDefinedParagraphProperty(Predicate<CTTextParagraphProperties> isSet,
                    Function<CTTextParagraphProperties, R> getter, int level) {
                levelSeen.set(level);
                CTTextParagraphProperties props = CTTextParagraphProperties.Factory.newInstance();
                props.setAlgn(STTextAlignType.JUST);
                return isSet.test(props) ? Optional.ofNullable(getter.apply(props)) : Optional.empty();
            }

            @Override
            public <R> Optional<R> findDefinedRunProperty(Predicate<CTTextCharacterProperties> isSet,
                    Function<CTTextCharacterProperties, R> getter, int level) {
                return Optional.empty();
            }
        };

        CTTextBody body = CTTextBody.Factory.newInstance();
        body.addNewBodyPr();
        XDDFTextBody textBody = new XDDFTextBody(parent, body);
        XDDFTextParagraph para = textBody.addNewParagraph();
        para.setIndentationLevel(4);

        assertEquals(TextAlignment.JUSTIFIED, para.getTextAlignment());
        assertEquals(4, levelSeen.get());
    }
}
