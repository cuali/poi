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

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTBevel;

/**
 * A bevel of a 3D cell.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFBevel {
    private final CTBevel bevel;

    @Internal
    public XDDFBevel(CTBevel bevel) {
        this.bevel = bevel;
    }

    @Internal
    public static XDDFBevel of(CTBevel bevel) {
        return bevel == null ? null : new XDDFBevel(bevel);
    }

    @Internal
    public CTBevel getXmlObject() {
        return bevel;
    }

    /**
     * @return the width in EMUs, or null if unset
     */
    public Long getWidth() {
        return bevel.isSetW() ? bevel.getW() : null;
    }

    /**
     * @param width the width in EMUs, or null to unset
     */
    public void setWidth(Long width) {
        if (width == null) {
            if (bevel.isSetW()) {
                bevel.unsetW();
            }
        } else {
            bevel.setW(width);
        }
    }

    /**
     * @return the height in EMUs, or null if unset
     */
    public Long getHeight() {
        return bevel.isSetH() ? bevel.getH() : null;
    }

    /**
     * @param height the height in EMUs, or null to unset
     */
    public void setHeight(Long height) {
        if (height == null) {
            if (bevel.isSetH()) {
                bevel.unsetH();
            }
        } else {
            bevel.setH(height);
        }
    }

    public BevelPresetType getPreset() {
        return bevel.isSetPrst() ? BevelPresetType.valueOf(bevel.getPrst()) : null;
    }

    public void setPreset(BevelPresetType preset) {
        if (preset == null) {
            if (bevel.isSetPrst()) {
                bevel.unsetPrst();
            }
        } else {
            bevel.setPrst(preset.underlying);
        }
    }
}
