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
import org.openxmlformats.schemas.drawingml.x2006.main.CTCell3D;

/**
 * The 3D properties of a table cell.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFCell3D {
    private final CTCell3D cell;

    @Internal
    public XDDFCell3D(CTCell3D cell) {
        this.cell = cell;
    }

    @Internal
    public static XDDFCell3D of(CTCell3D cell) {
        return cell == null ? null : new XDDFCell3D(cell);
    }

    @Internal
    public CTCell3D getXmlObject() {
        return cell;
    }

    public PresetMaterialType getPresetMaterial() {
        return cell.isSetPrstMaterial() ? PresetMaterialType.valueOf(cell.getPrstMaterial()) : null;
    }

    public void setPresetMaterial(PresetMaterialType material) {
        if (material == null) {
            if (cell.isSetPrstMaterial()) {
                cell.unsetPrstMaterial();
            }
        } else {
            cell.setPrstMaterial(material.underlying);
        }
    }

    public XDDFBevel getBevel() {
        return XDDFBevel.of(cell.getBevel());
    }

    public XDDFBevel getOrCreateBevel() {
        return XDDFBevel.of(cell.getBevel() == null ? cell.addNewBevel() : cell.getBevel());
    }

    public XDDFLightRig getLightRig() {
        return XDDFLightRig.of(cell.getLightRig());
    }

    public XDDFLightRig getOrCreateLightRig() {
        return XDDFLightRig.of(cell.isSetLightRig() ? cell.getLightRig() : cell.addNewLightRig());
    }

    public XDDFExtensionList getExtensionList() {
        return cell.isSetExtLst() ? new XDDFExtensionList(cell.getExtLst()) : null;
    }

    public XDDFExtensionList getOrCreateExtensionList() {
        return new XDDFExtensionList(cell.isSetExtLst() ? cell.getExtLst() : cell.addNewExtLst());
    }
}
