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
import org.openxmlformats.schemas.drawingml.x2006.main.CTFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGradientFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGroupFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTLineProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNoFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPatternFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTSolidColorFillProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableCellProperties;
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
     * The fill variants are checked in the order solid, gradient,
     * blip/picture, pattern, group, no fill. For well formed documents only
     * one variant is set.
     *
     * @param fill the schema object containing the fill
     * @return the wrapped fill, or null if no fill is set or the type isn't supported
     */
    @Internal
    static XDDFFillProperties of(XmlObject fill) {
        if (fill == null) {
            return null;
        }
        if (fill instanceof CTNoFillProperties noFill) {
            return new XDDFNoFillProperties(noFill);
        } else if (fill instanceof CTSolidColorFillProperties solidFill) {
            return new XDDFSolidFillProperties(solidFill);
        } else if (fill instanceof CTGradientFillProperties gradFill) {
            return new XDDFGradientFillProperties(gradFill);
        } else if (fill instanceof CTBlipFillProperties blipFill) {
            return new XDDFPictureFillProperties(blipFill);
        } else if (fill instanceof CTPatternFillProperties pattFill) {
            return new XDDFPatternFillProperties(pattFill);
        } else if (fill instanceof CTGroupFillProperties grpFill) {
            return new XDDFGroupFillProperties(grpFill);
        } else if (fill instanceof CTShapeProperties shape) {
            if (shape.isSetSolidFill()) {
                return new XDDFSolidFillProperties(shape.getSolidFill());
            } else if (shape.isSetGradFill()) {
                return new XDDFGradientFillProperties(shape.getGradFill());
            } else if (shape.isSetBlipFill()) {
                return new XDDFPictureFillProperties(shape.getBlipFill());
            } else if (shape.isSetPattFill()) {
                return new XDDFPatternFillProperties(shape.getPattFill());
            } else if (shape.isSetGrpFill()) {
                return new XDDFGroupFillProperties(shape.getGrpFill());
            } else if (shape.isSetNoFill()) {
                return new XDDFNoFillProperties(shape.getNoFill());
            }
        } else if (fill instanceof CTTableCellProperties cell) {
            if (cell.isSetSolidFill()) {
                return new XDDFSolidFillProperties(cell.getSolidFill());
            } else if (cell.isSetGradFill()) {
                return new XDDFGradientFillProperties(cell.getGradFill());
            } else if (cell.isSetBlipFill()) {
                return new XDDFPictureFillProperties(cell.getBlipFill());
            } else if (cell.isSetPattFill()) {
                return new XDDFPatternFillProperties(cell.getPattFill());
            } else if (cell.isSetGrpFill()) {
                return new XDDFGroupFillProperties(cell.getGrpFill());
            } else if (cell.isSetNoFill()) {
                return new XDDFNoFillProperties(cell.getNoFill());
            }
        } else if (fill instanceof CTTextCharacterProperties text) {
            if (text.isSetSolidFill()) {
                return new XDDFSolidFillProperties(text.getSolidFill());
            } else if (text.isSetGradFill()) {
                return new XDDFGradientFillProperties(text.getGradFill());
            } else if (text.isSetBlipFill()) {
                return new XDDFPictureFillProperties(text.getBlipFill());
            } else if (text.isSetPattFill()) {
                return new XDDFPatternFillProperties(text.getPattFill());
            } else if (text.isSetGrpFill()) {
                return new XDDFGroupFillProperties(text.getGrpFill());
            } else if (text.isSetNoFill()) {
                return new XDDFNoFillProperties(text.getNoFill());
            }
        } else if (fill instanceof CTFillProperties fillProps) {
            if (fillProps.isSetSolidFill()) {
                return new XDDFSolidFillProperties(fillProps.getSolidFill());
            } else if (fillProps.isSetGradFill()) {
                return new XDDFGradientFillProperties(fillProps.getGradFill());
            } else if (fillProps.isSetBlipFill()) {
                return new XDDFPictureFillProperties(fillProps.getBlipFill());
            } else if (fillProps.isSetPattFill()) {
                return new XDDFPatternFillProperties(fillProps.getPattFill());
            } else if (fillProps.isSetGrpFill()) {
                return new XDDFGroupFillProperties(fillProps.getGrpFill());
            } else if (fillProps.isSetNoFill()) {
                return new XDDFNoFillProperties(fillProps.getNoFill());
            }
        } else if (fill instanceof CTLineProperties line) {
            if (line.isSetSolidFill()) {
                return new XDDFSolidFillProperties(line.getSolidFill());
            } else if (line.isSetGradFill()) {
                return new XDDFGradientFillProperties(line.getGradFill());
            } else if (line.isSetPattFill()) {
                return new XDDFPatternFillProperties(line.getPattFill());
            } else if (line.isSetNoFill()) {
                return new XDDFNoFillProperties(line.getNoFill());
            }
        }
        return null;
    }
}
