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
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyleCellStyle;

/**
 * The cell style of a table style part.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTableStyleCellStyle {
    private final CTTableStyleCellStyle style;

    @Internal
    public XDDFTableStyleCellStyle(CTTableStyleCellStyle style) {
        this.style = style;
    }

    @Internal
    public static XDDFTableStyleCellStyle of(CTTableStyleCellStyle style) {
        return style == null ? null : new XDDFTableStyleCellStyle(style);
    }

    @Internal
    public CTTableStyleCellStyle getXmlObject() {
        return style;
    }

    public boolean isSetFill() {
        return style.isSetFill();
    }

    /**
     * @return the fill of this cell style, or null if none is set
     */
    public XDDFFillProperties getFillProperties() {
        return style.isSetFill() ? XDDFFillChoice.get(style.getFill()) : null;
    }

    public void setFillProperties(XDDFFillProperties properties) {
        if (properties == null) {
            if (style.isSetFill()) {
                style.unsetFill();
            }
        } else {
            unsetFillReference();
            XDDFFillChoice.set(style.isSetFill() ? style.getFill() : style.addNewFill(), properties);
        }
    }

    public boolean isSetFillReference() {
        return style.isSetFillRef();
    }

    /**
     * @return the style matrix reference of this cell style, or null if none is set
     */
    public XDDFStyleMatrixReference getFillReference() {
        return style.isSetFillRef() ? new XDDFStyleMatrixReference(style.getFillRef()) : null;
    }

    public XDDFStyleMatrixReference getOrCreateFillReference() {
        if (!style.isSetFillRef()) {
            unsetFill();
            style.addNewFillRef();
        }
        return new XDDFStyleMatrixReference(style.getFillRef());
    }

    public void setFillReference(XDDFStyleMatrixReference reference) {
        if (reference == null) {
            if (style.isSetFillRef()) {
                style.unsetFillRef();
            }
        } else {
            unsetFill();
            style.setFillRef(reference.getXmlObject());
        }
    }

    private void unsetFill() {
        if (style.isSetFill()) {
            style.unsetFill();
        }
    }

    private void unsetFillReference() {
        if (style.isSetFillRef()) {
            style.unsetFillRef();
        }
    }

    /**
     * @return the cell borders of this style, or null if none are set
     * @since 6.1.0
     */
    public XDDFTableCellBorderStyle getCellBorders() {
        return XDDFTableCellBorderStyle.of(style.getTcBdr());
    }

    /**
     * @return the cell borders of this style, creating them if necessary
     * @since 6.1.0
     */
    public XDDFTableCellBorderStyle getOrCreateCellBorders() {
        return XDDFTableCellBorderStyle.of(style.isSetTcBdr() ? style.getTcBdr() : style.addNewTcBdr());
    }

    /**
     * @since 6.1.0
     */
    public void unsetCellBorders() {
        if (style.isSetTcBdr()) {
            style.unsetTcBdr();
        }
    }

    /**
     * @return the 3D properties of this style, or null if none are set
     * @since 6.1.0
     */
    public XDDFCell3D getCell3D() {
        return XDDFCell3D.of(style.getCell3D());
    }

    /**
     * @return the 3D properties of this style, creating them if necessary
     * @since 6.1.0
     */
    public XDDFCell3D getOrCreateCell3D() {
        return XDDFCell3D.of(style.isSetCell3D() ? style.getCell3D() : style.addNewCell3D());
    }

    /**
     * @since 6.1.0
     */
    public void unsetCell3D() {
        if (style.isSetCell3D()) {
            style.unsetCell3D();
        }
    }
}
