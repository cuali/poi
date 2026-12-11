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

import org.apache.poi.sl.usermodel.PresetColor;
import java.awt.Color;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSystemColor;

@Beta
public class XDDFColorSystemDefined extends XDDFColor {
    private CTSystemColor color;

    public XDDFColorSystemDefined(SystemColor color) {
        this(CTSystemColor.Factory.newInstance(), CTColor.Factory.newInstance());
        setValue(color);
        container.setSysClr(this.color);
        // XmlBeans copies the element when it is attached, so operate on the
        // stored copy from here on instead of the detached original
        this.color = container.getSysClr();
    }

    @Internal
    protected XDDFColorSystemDefined(CTSystemColor color) {
        this(color, null);
    }

    @Internal
    protected XDDFColorSystemDefined(CTSystemColor color, CTColor container) {
        super(container);
        this.color = color;
    }

    @Override
    @Internal
    protected XmlObject getXmlObject() {
        return color;
    }

    public SystemColor getValue() {
        return SystemColor.valueOf(color.getVal());
    }

    public void setValue(SystemColor value) {
        color.setVal(value.underlying);
    }

    public byte[] getLastColor() {
        if (color.isSetLastClr()) {
            return color.getLastClr();
        } else {
            return null;
        }
    }

    public void setLastColor(byte[] last) {
        if (last == null) {
            if (color.isSetLastClr()) {
                color.unsetLastClr();
            }
        } else {
            color.setLastClr(last);
        }
    }

    /**
     * @since 6.1.0
     */
    public Color toAWTColor() {
        byte[] last = color.isSetLastClr() ? color.getLastClr() : null;
        if (last != null && last.length >= 3) {
            return new Color(0xFF & last[0], 0xFF & last[1], 0xFF & last[2]);
        }
        // fall back to the preset of the system color for a missing or malformed last color
        org.apache.poi.sl.usermodel.PresetColor preset =
            org.apache.poi.sl.usermodel.PresetColor.valueOfOoxmlId(color.getVal().toString());
        return (preset != null && preset.color != null) ? preset.color : Color.black;
    }
}
