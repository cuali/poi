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

import javax.xml.namespace.QName;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;

/**
 * A single colour transform, e.g. {@code <a:tint val="45000"/>}.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFColorTransform {
    private static final QName VAL_ATTR = new QName("val");

    private final ColorTransformType type;
    private final XmlObject transform;

    @Internal
    public XDDFColorTransform(ColorTransformType type, XmlObject transform) {
        this.type = type;
        this.transform = transform;
    }

    public ColorTransformType getType() {
        return type;
    }

    @Internal
    public XmlObject getXmlObject() {
        return transform;
    }

    /**
     * Returns the raw value of the transform. Percentages are scaled by 1000
     * (100% = 100000) and angles are in 60000ths of a degree.
     *
     * @return the raw value, or null if the transform has no value
     */
    public Integer getValue() {
        try (XmlCursor cur = transform.newCursor()) {
            String val = cur.getAttributeText(VAL_ATTR);
            return val == null || val.isEmpty() ? null : Integer.valueOf(val);
        }
    }

    /**
     * @param value the raw value, or null to remove the value
     */
    public void setValue(Integer value) {
        try (XmlCursor cur = transform.newCursor()) {
            if (value == null) {
                if (cur.getAttributeText(VAL_ATTR) != null) {
                    cur.removeAttribute(VAL_ATTR);
                }
            } else {
                cur.setAttributeText(VAL_ATTR, String.valueOf(value));
            }
        }
    }

    /**
     * Finds the first transform of the given type in a colour element or in the
     * first child of a fill element, e.g. in {@code <a:srgbClr>} or in
     * {@code <a:solidFill><a:schemeClr>}.
     *
     * @param color the colour or fill element
     * @param type the transform type
     * @return the transform, or null if not found
     */
    @Internal
    public static XDDFColorTransform find(XmlObject color, ColorTransformType type) {
        if (color == null || type == null) {
            return null;
        }
        try (XmlCursor cur = color.newCursor()) {
            if (cur.toChild(type.getQName())) {
                return new XDDFColorTransform(type, cur.getObject());
            }
            if (cur.toFirstChild() && cur.toChild(type.getQName())) {
                return new XDDFColorTransform(type, cur.getObject());
            }
        }
        return null;
    }

    /**
     * @return the value as percentage (100% = 100.0), or null if unset
     */
    public Double getPercentValue() {
        Integer value = getValue();
        return value == null ? null : value / 1000d;
    }

    /**
     * @param percent the value as percentage (100% = 100.0), or null to remove the value
     */
    public void setPercentValue(Double percent) {
        setValue(percent == null ? null : (int) Math.rint(percent * 1000d));
    }

    /**
     * @return the value as degrees, or null if unset
     */
    public Double getAngleValue() {
        Integer value = getValue();
        return value == null ? null : value / 60000d;
    }

    /**
     * @param degrees the value as degrees, or null to remove the value
     */
    public void setAngleValue(Double degrees) {
        setValue(degrees == null ? null : (int) Math.rint(degrees * 60000d));
    }
}
