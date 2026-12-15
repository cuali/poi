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
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualPictureProperties;

/**
 * The non-visual picture properties of a drawing element.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFNonVisualPictureProperties {
    private final CTNonVisualPictureProperties props;

    @Internal
    public XDDFNonVisualPictureProperties(CTNonVisualPictureProperties props) {
        this.props = props;
    }

    @Internal
    public static XDDFNonVisualPictureProperties of(CTNonVisualPictureProperties props) {
        return props == null ? null : new XDDFNonVisualPictureProperties(props);
    }

    @Internal
    public static XDDFNonVisualPictureProperties of(XmlObject object) {
        return object instanceof CTNonVisualPictureProperties props
            ? new XDDFNonVisualPictureProperties(props)
            : null;
    }

    @Internal
    public CTNonVisualPictureProperties getXmlObject() {
        return props;
    }

    /**
     * @return whether the picture keeps its aspect ratio when resized, or null if unset
     */
    public Boolean isPreferRelativeResize() {
        return props.isSetPreferRelativeResize() ? props.getPreferRelativeResize() : null;
    }

    /**
     * @param prefer whether the picture keeps its aspect ratio when resized, or null to unset
     */
    public void setPreferRelativeResize(Boolean prefer) {
        if (prefer == null) {
            if (props.isSetPreferRelativeResize()) {
                props.unsetPreferRelativeResize();
            }
        } else {
            props.setPreferRelativeResize(prefer);
        }
    }

    public XDDFExtensionList getExtensionList() {
        return props.isSetExtLst() ? new XDDFExtensionList(props.getExtLst()) : null;
    }

    public XDDFExtensionList getOrCreateExtensionList() {
        return new XDDFExtensionList(props.isSetExtLst() ? props.getExtLst() : props.addNewExtLst());
    }
}
