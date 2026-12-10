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

package org.apache.poi.xddf.usermodel.legacy;

import org.apache.poi.xddf.usermodel.XDDFNonVisualDrawingProperties;
import org.apache.poi.xddf.usermodel.XDDFNonVisualGraphicFrameProperties;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGvmlGraphicFrameNonVisual;

/**
 * The non-visual properties of a legacy (VML-compatible) drawing graphic frame.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFLegacyGraphicFrameNonVisual {
    private final CTGvmlGraphicFrameNonVisual nonVisual;

    @Internal
    public XDDFLegacyGraphicFrameNonVisual(CTGvmlGraphicFrameNonVisual nonVisual) {
        this.nonVisual = nonVisual;
    }

    @Internal
    public static XDDFLegacyGraphicFrameNonVisual of(CTGvmlGraphicFrameNonVisual nonVisual) {
        return nonVisual == null ? null : new XDDFLegacyGraphicFrameNonVisual(nonVisual);
    }

    @Internal
    public static XDDFLegacyGraphicFrameNonVisual of(XmlObject object) {
        return object instanceof CTGvmlGraphicFrameNonVisual nonVisual
            ? new XDDFLegacyGraphicFrameNonVisual(nonVisual)
            : null;
    }

    @Internal
    public CTGvmlGraphicFrameNonVisual getXmlObject() {
        return nonVisual;
    }

    /**
     * @return the common non-visual drawing properties
     */
    public XDDFNonVisualDrawingProperties getNonVisualDrawingProperties() {
        return XDDFNonVisualDrawingProperties.of(nonVisual.getCNvPr());
    }

    /**
     * @return the non-visual graphic frame properties
     */
    public XDDFNonVisualGraphicFrameProperties getNonVisualGraphicFrameProps() {
        return XDDFNonVisualGraphicFrameProperties.of(nonVisual.getCNvGraphicFramePr());
    }

    /**
     * @return the non-visual graphic frame properties, creating them if necessary
     */
    public XDDFNonVisualGraphicFrameProperties getOrCreateNonVisualGraphicFrameProps() {
        return XDDFNonVisualGraphicFrameProperties.of(
            nonVisual.getCNvGraphicFramePr() == null
                ? nonVisual.addNewCNvGraphicFramePr()
                : nonVisual.getCNvGraphicFramePr());
    }
}
