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

import org.apache.poi.ooxml.util.POIXMLUnits;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTFlatText;

/**
 * The flat text settings of the text body properties.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFFlatText {
    private final CTFlatText flat;

    @Internal
    public XDDFFlatText(CTFlatText flat) {
        this.flat = flat;
    }

    @Internal
    public static XDDFFlatText of(CTFlatText flat) {
        return flat == null ? null : new XDDFFlatText(flat);
    }

    @Internal
    public CTFlatText getXmlObject() {
        return flat;
    }

    /**
     * @return the z coordinate in EMUs, or null if unset
     */
    public Long getZ() {
        return flat.isSetZ() ? POIXMLUnits.parseLength(flat.xgetZ()) : null;
    }

    /**
     * @param z the z coordinate in EMUs, or null to unset
     */
    public void setZ(Long z) {
        if (z == null) {
            if (flat.isSetZ()) {
                flat.unsetZ();
            }
        } else {
            flat.setZ(z);
        }
    }
}
