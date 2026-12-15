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
import org.openxmlformats.schemas.drawingml.x2006.main.CTEffectProperties;

/**
 * A choice between an effect list and an effect container.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFEffectProperties {
    private final CTEffectProperties properties;

    @Internal
    public XDDFEffectProperties(CTEffectProperties properties) {
        this.properties = properties;
    }

    @Internal
    public static XDDFEffectProperties of(CTEffectProperties properties) {
        return properties == null ? null : new XDDFEffectProperties(properties);
    }

    @Internal
    public CTEffectProperties getXmlObject() {
        return properties;
    }

    public XDDFEffectList getEffectList() {
        return properties.isSetEffectLst() ? new XDDFEffectList(properties.getEffectLst()) : null;
    }

    public XDDFEffectList getOrCreateEffectList() {
        if (!properties.isSetEffectLst()) {
            if (properties.isSetEffectDag()) {
                properties.unsetEffectDag();
            }
            properties.addNewEffectLst();
        }
        return new XDDFEffectList(properties.getEffectLst());
    }

    public XDDFEffectContainer getEffectContainer() {
        return properties.isSetEffectDag() ? new XDDFEffectContainer(properties.getEffectDag()) : null;
    }

    public XDDFEffectContainer getOrCreateEffectContainer() {
        if (!properties.isSetEffectDag()) {
            if (properties.isSetEffectLst()) {
                properties.unsetEffectLst();
            }
            properties.addNewEffectDag();
        }
        return new XDDFEffectContainer(properties.getEffectDag());
    }
}
