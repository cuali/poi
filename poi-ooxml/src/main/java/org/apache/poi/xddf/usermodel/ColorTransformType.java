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

import org.openxmlformats.schemas.drawingml.x2006.main.CTColor;

/**
 * The colour transforms of the {@code EG_ColorTransform} group.
 *
 * @since 6.1.0
 */
public enum ColorTransformType {
    ALPHA("alpha"),
    ALPHA_OFF("alphaOff"),
    ALPHA_MOD("alphaMod"),
    HUE("hue"),
    HUE_OFF("hueOff"),
    HUE_MOD("hueMod"),
    SAT("sat"),
    SAT_OFF("satOff"),
    SAT_MOD("satMod"),
    LUM("lum"),
    LUM_OFF("lumOff"),
    LUM_MOD("lumMod"),
    RED("red"),
    RED_OFF("redOff"),
    RED_MOD("redMod"),
    GREEN("green"),
    GREEN_OFF("greenOff"),
    GREEN_MOD("greenMod"),
    BLUE("blue"),
    BLUE_OFF("blueOff"),
    BLUE_MOD("blueMod"),
    GAMMA("gamma"),
    INV_GAMMA("invGamma"),
    COMP("comp"),
    INV("inv"),
    GRAY("gray"),
    SHADE("shade"),
    TINT("tint");

    private static final String NAMESPACE = CTColor.type.getName().getNamespaceURI();

    private final String localName;

    ColorTransformType(String localName) {
        this.localName = localName;
    }

    /**
     * @return the element name of this transform
     */
    public QName getQName() {
        return new QName(NAMESPACE, localName);
    }

    /**
     * @param name the element name
     * @return the transform type for the given element name, or null if it isn't a transform
     */
    public static ColorTransformType valueOf(QName name) {
        if (name == null || !NAMESPACE.equals(name.getNamespaceURI())) {
            return null;
        }
        for (ColorTransformType value : values()) {
            if (value.localName.equals(name.getLocalPart())) {
                return value;
            }
        }
        return null;
    }
}
