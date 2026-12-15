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
import org.openxmlformats.schemas.drawingml.x2006.main.CTBlipFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTFillOverlayEffect;
import org.openxmlformats.schemas.drawingml.x2006.main.CTFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGradientFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGroupFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGroupShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNoFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPatternFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSolidColorFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableCellProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties;

@Beta
public interface XDDFFillProperties {
    /**
     * @return the underlying xml object
     */
    @Internal
    XmlObject getXmlObject();

    /**
     * Wraps the fill of a schema type that contains an {@code EG_FillProperties}
     * choice group or a single fill element.
     * <p>
     * The instantiation of the fill variants of a container is delegated to
     * {@link XDDFFillChoice}. For well formed documents only one variant is set.
     *
     * @param container the schema object containing the fill
     * @return the wrapped fill, or null if no fill is set or the type isn't supported
     */
    @Internal
    static XDDFFillProperties forContainer(XmlObject container) {
        if (container == null) {
            return null;
        }
        if (container instanceof CTShapeProperties props) {
            return XDDFFillChoice.get(props);
        } else if (container instanceof CTGroupShapeProperties props) {
            return XDDFFillChoice.get(props);
        } else if (container instanceof CTFillOverlayEffect effect) {
            return XDDFFillChoice.get(effect);
        } else if (container instanceof CTTableProperties props) {
            return XDDFFillChoice.get(props);
        } else if (container instanceof CTTableCellProperties props) {
            return XDDFFillChoice.get(props);
        } else if (container instanceof CTFillProperties props) {
            return XDDFFillChoice.get(props);
        } else if (container instanceof CTTextCharacterProperties props) {
            return XDDFFillChoice.get(props);
        } else if (container instanceof CTLineProperties props) {
            return XDDFFillChoice.get(props);
        }
        // a bare fill choice element, e.g. <a:srgbClr> or <a:noFill>
        if (container instanceof CTNoFillProperties noFill) {
            return new XDDFNoFillProperties(noFill);
        } else if (container instanceof CTSolidColorFillProperties solidFill) {
            return new XDDFSolidFillProperties(solidFill);
        } else if (container instanceof CTGradientFillProperties gradFill) {
            return new XDDFGradientFillProperties(gradFill);
        } else if (container instanceof CTBlipFillProperties blipFill) {
            return new XDDFPictureFillProperties(blipFill);
        } else if (container instanceof CTPatternFillProperties pattFill) {
            return new XDDFPatternFillProperties(pattFill);
        } else if (container instanceof CTGroupFillProperties grpFill) {
            return new XDDFGroupFillProperties(grpFill);
        }
        return null;
    }
}
