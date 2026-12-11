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

import java.awt.Color;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.function.Function;

import org.apache.poi.sl.draw.DrawPaint;
import org.apache.poi.util.MathUtil;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTHslColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPresetColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSRgbColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTScRgbColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSchemeColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSystemColor;

@Beta
public abstract class XDDFColor {
    protected CTColor container;

    @Internal
    protected XDDFColor(CTColor container) {
        this.container = container;
    }

    public static XDDFColor from(byte[] color) {
        return new XDDFColorRgbBinary(color);
    }

    public static XDDFColor from(int red, int green, int blue) {
        return new XDDFColorRgbPercent(red, green, blue);
    }

    public static XDDFColor from(PresetColor color) {
        return new XDDFColorPreset(color);
    }

    public static XDDFColor from(SchemeColor color) {
        return new XDDFColorSchemeBased(color);
    }

    public static XDDFColor from(SystemColor color) {
        return new XDDFColorSystemDefined(color);
    }

    /**
     * Creates a DrawingML colour from an AWT colour. Integer byte components
     * are written as sRGB, other colours as scRGB. The alpha value is preserved
     * as alpha transform if it isn't opaque.
     *
     * @param color the AWT colour
     * @return the DrawingML colour, or null if the colour is null
     * @since 6.1.0
     */
    public static XDDFColor from(Color color) {
        if (color == null) {
            return null;
        }
        float[] rgbaf = color.getRGBComponents(null);
        boolean addAlpha = (rgbaf.length == 4 && rgbaf[3] < 1f);
        XDDFColor result;
        // see office open xml part 4 - 5.1.2.2.30 and 5.1.2.2.32
        if (isInt(rgbaf[0]) && isInt(rgbaf[1]) && isInt(rgbaf[2])) {
            // sRGB has a gamma of 2.2
            result = new XDDFColorRgbBinary(
                new byte[]{(byte) color.getRed(), (byte) color.getGreen(), (byte) color.getBlue()});
        } else {
            XDDFColorRgbPercent rgb = new XDDFColorRgbPercent(0, 0, 0);
            double[] scRGB = DrawPaint.RGB2SCRGB(color);
            rgb.setRed(percent(scRGB[0]));
            rgb.setGreen(percent(scRGB[1]));
            rgb.setBlue(percent(scRGB[2]));
            result = rgb;
        }
        if (addAlpha) {
            result.addTransform(ColorTransformType.ALPHA).setPercentValue(rgbaf[3] * 100d);
        }
        return result;
    }

    private static int percent(double value) {
        return MathUtil.safeDoubleToInt(Math.rint(value * 100_000d));
    }

    /**
     * @return true, if this is an integer color value
     */
    private static boolean isInt(float f) {
        return Math.abs((f * 255d) - Math.rint(f * 255d)) < 0.00001;
    }

    @Internal
    public static XDDFColor forColorContainer(CTColor container) {
        if (container.isSetHslClr()) {
            return new XDDFColorHsl(container.getHslClr(), container);
        } else if (container.isSetPrstClr()) {
            return new XDDFColorPreset(container.getPrstClr(), container);
        } else if (container.isSetSchemeClr()) {
            return new XDDFColorSchemeBased(container.getSchemeClr(), container);
        } else if (container.isSetScrgbClr()) {
            return new XDDFColorRgbPercent(container.getScrgbClr(), container);
        } else if (container.isSetSrgbClr()) {
            return new XDDFColorRgbBinary(container.getSrgbClr(), container);
        } else if (container.isSetSysClr()) {
            return new XDDFColorSystemDefined(container.getSysClr(), container);
        }
        return null;
    }

    /**
     * Wraps a bare colour choice element, e.g. {@code <a:srgbClr>} without the
     * surrounding colour container.
     *
     * @param choice the colour choice element
     * @return the wrapped colour, or null if the element isn't a colour choice
     * @since 6.1.0
     */
    @Internal
    public static XDDFColor forColorChoice(XmlObject choice) {
        if (choice instanceof CTHslColor hsl) {
            return new XDDFColorHsl(hsl);
        } else if (choice instanceof CTPresetColor prst) {
            return new XDDFColorPreset(prst);
        } else if (choice instanceof CTSchemeColor scheme) {
            return new XDDFColorSchemeBased(scheme);
        } else if (choice instanceof CTScRgbColor scrgb) {
            return new XDDFColorRgbPercent(scrgb);
        } else if (choice instanceof CTSRgbColor srgb) {
            return new XDDFColorRgbBinary(srgb);
        } else if (choice instanceof CTSystemColor sys) {
            return new XDDFColorSystemDefined(sys);
        }
        return null;
    }

    @Internal
    public CTColor getColorContainer() {
        return container;
    }

    @Internal
    protected abstract XmlObject getXmlObject();

    /**
     * @return the colour transforms of this colour, in document order
     * @since 6.1.0
     */
    public List<XDDFColorTransform> getTransforms() {
        List<XDDFColorTransform> result = new ArrayList<>();
        try (XmlCursor cur = getXmlObject().newCursor()) {
            for (boolean hasNext = cur.toFirstChild(); hasNext; hasNext = cur.toNextSibling()) {
                ColorTransformType type = ColorTransformType.valueOf(cur.getName());
                if (type != null) {
                    result.add(new XDDFColorTransform(type, cur.getObject()));
                }
            }
        }
        return Collections.unmodifiableList(result);
    }

    /**
     * @param type the transform type
     * @return the first transform of the given type, or null if unset
     * @since 6.1.0
     */
    public XDDFColorTransform getTransform(ColorTransformType type) {
        for (XDDFColorTransform transform : getTransforms()) {
            if (transform.getType() == type) {
                return transform;
            }
        }
        return null;
    }

    /**
     * Appends a transform of the given type.
     *
     * @param type the transform type
     * @return the new transform
     * @since 6.1.0
     */
    public XDDFColorTransform addTransform(ColorTransformType type) {
        if (type == null) {
            throw new IllegalArgumentException("type must not be null");
        }
        try (XmlCursor cur = getXmlObject().newCursor()) {
            cur.toEndToken();
            cur.insertElement(type.getQName());
        }
        List<XDDFColorTransform> transforms = getTransforms();
        return transforms.get(transforms.size() - 1);
    }

    /**
     * Removes the first transform of the given type.
     *
     * @param type the transform type
     * @since 6.1.0
     */
    public void removeTransform(ColorTransformType type) {
        XDDFColorTransform transform = getTransform(type);
        if (transform != null) {
            try (XmlCursor cur = transform.getXmlObject().newCursor()) {
                cur.removeXml();
            }
        }
    }

    /**
     * Removes all colour transforms.
     *
     * @since 6.1.0
     */
    public void clearTransforms() {
        for (XDDFColorTransform transform : getTransforms()) {
            try (XmlCursor cur = transform.getXmlObject().newCursor()) {
                cur.removeXml();
            }
        }
    }

    /**
     * @return the colour as AWT colour, or null if it can't be resolved
     *     (e.g. a scheme colour without a resolver)
     * @since 6.1.0
     */
    public Color getAWTColor() {
        return getAWTColor(null);
    }

    /**
     * Resolves the colour to an AWT colour, applying the colour space
     * conversions of the DrawingML colour variants. The DrawingML colour
     * transforms (alpha, tint, shade, hue, saturation, luminance) are not
     * applied, they are handled by the renderers.
     *
     * @param schemeResolver resolves a scheme colour to its theme colour,
     *     may be null if no scheme colours are expected
     * @return the AWT colour, or null if it can't be resolved
     * @since 6.1.0
     */
    public Color getAWTColor(Function<SchemeColor, XDDFColor> schemeResolver) {
        if (this instanceof XDDFColorRgbBinary rgb) {
            return rgb.toAWTColorBase();
        } else if (this instanceof XDDFColorRgbPercent scrgb) {
            return scrgb.toAWTColor();
        } else if (this instanceof XDDFColorHsl hsl) {
            return hsl.toAWTColor();
        } else if (this instanceof XDDFColorPreset preset) {
            return preset.toAWTColor();
        } else if (this instanceof XDDFColorSystemDefined system) {
            return system.toAWTColor();
        } else if (this instanceof XDDFColorSchemeBased scheme) {
            if (schemeResolver == null) {
                return null;
            }
            XDDFColor resolved = schemeResolver.apply(scheme.getValue());
            return resolved == null ? null : resolved.getAWTColor(schemeResolver);
        }
        return null;
    }
}
