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
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTColor;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPresetColor;

@Beta
public class XDDFColorPreset extends XDDFColor {
    private CTPresetColor color;

    public XDDFColorPreset(PresetColor color) {
        this(CTPresetColor.Factory.newInstance(), CTColor.Factory.newInstance());
        setValue(color);
        container.setPrstClr(this.color);
        // XmlBeans copies the element when it is attached, so operate on the
        // stored copy from here on instead of the detached original
        this.color = container.getPrstClr();
    }

    @Internal
    protected XDDFColorPreset(CTPresetColor color) {
        this(color, null);
    }

    @Internal
    protected XDDFColorPreset(CTPresetColor color, CTColor container) {
        super(container);
        this.color = color;
    }

    @Override
    @Internal
    protected XmlObject getXmlObject() {
        return color;
    }

    public PresetColor getValue() {
        if (color.xgetVal() != null) {
            return PresetColor.valueOf(color.getVal());
        } else {
            return null;
        }
    }

    public void setValue(PresetColor value) {
        if (value == null) {
            if (color.xgetVal() != null) {
                // TODO: val is a requires attribute - removing a preset must be done in the parent container
                color.setVal(PresetColor.WHITE.underlying);
            }
        } else {
            color.setVal(value.underlying);
        }
    }

    /**
     * @since 6.1.0
     */
    public Color toAWTColor() {
        // map via the raw schema value, the XDDF enum is a subset of the preset colors
        org.apache.poi.sl.usermodel.PresetColor slColor =
            org.apache.poi.sl.usermodel.PresetColor.valueOfOoxmlId(color.getVal().toString());
        return slColor == null ? null : slColor.color;
    }
}
