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
import org.openxmlformats.schemas.drawingml.x2006.main.CTLightRig;

/**
 * The light rig of a 3D cell.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLightRig {
    private final CTLightRig rig;

    @Internal
    public XDDFLightRig(CTLightRig rig) {
        this.rig = rig;
    }

    @Internal
    public static XDDFLightRig of(CTLightRig rig) {
        return rig == null ? null : new XDDFLightRig(rig);
    }

    @Internal
    public CTLightRig getXmlObject() {
        return rig;
    }

    public LightRigType getType() {
        return rig.xgetRig() == null ? null : LightRigType.valueOf(rig.getRig());
    }

    public void setType(LightRigType type) {
        // the rig attribute is required, a null value is ignored
        if (type != null) {
            rig.setRig(type.underlying);
        }
    }

    public LightRigDirection getDirection() {
        return rig.xgetDir() == null ? null : LightRigDirection.valueOf(rig.getDir());
    }

    public void setDirection(LightRigDirection direction) {
        // the dir attribute is required, a null value is ignored
        if (direction != null) {
            rig.setDir(direction.underlying);
        }
    }
}
