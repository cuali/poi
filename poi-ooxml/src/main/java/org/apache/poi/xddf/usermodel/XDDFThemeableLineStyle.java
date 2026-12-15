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
import org.openxmlformats.schemas.drawingml.x2006.main.CTThemeableLineStyle;

/**
 * A line style which is either defined directly or referenced from the
 * theme's style matrix.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFThemeableLineStyle {
    private final CTThemeableLineStyle style;

    @Internal
    public XDDFThemeableLineStyle(CTThemeableLineStyle style) {
        this.style = style;
    }

    @Internal
    public static XDDFThemeableLineStyle of(CTThemeableLineStyle style) {
        return style == null ? null : new XDDFThemeableLineStyle(style);
    }

    @Internal
    public CTThemeableLineStyle getXmlObject() {
        return style;
    }

    /**
     * @return the line properties, or null if unset
     */
    public XDDFLineProperties getLineProperties() {
        return style.isSetLn() ? new XDDFLineProperties(style.getLn()) : null;
    }

    /**
     * @return the line properties, creating them if necessary. A line style
     *     reference is removed, because both are alternatives.
     */
    public XDDFLineProperties getOrCreateLineProperties() {
        if (!style.isSetLn()) {
            unsetLineReference();
            style.addNewLn();
        }
        return new XDDFLineProperties(style.getLn());
    }

    public void unsetLineProperties() {
        if (style.isSetLn()) {
            style.unsetLn();
        }
    }

    /**
     * @return the style matrix reference, or null if unset
     */
    public XDDFStyleMatrixReference getLineReference() {
        return style.isSetLnRef() ? new XDDFStyleMatrixReference(style.getLnRef()) : null;
    }

    /**
     * @return the style matrix reference, creating it if necessary. Direct line
     *     properties are removed, because both are alternatives.
     */
    public XDDFStyleMatrixReference getOrCreateLineReference() {
        if (!style.isSetLnRef()) {
            unsetLineProperties();
            style.addNewLnRef();
        }
        return new XDDFStyleMatrixReference(style.getLnRef());
    }

    /**
     * @param reference the style matrix reference, or null to unset
     */
    public void setLineReference(XDDFStyleMatrixReference reference) {
        if (reference == null) {
            unsetLineReference();
        } else {
            unsetLineProperties();
            style.setLnRef(reference.getXmlObject());
        }
    }

    private void unsetLineReference() {
        if (style.isSetLnRef()) {
            style.unsetLnRef();
        }
    }
}
