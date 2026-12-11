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

import java.util.Arrays;
import java.util.Collections;
import java.util.List;

import org.apache.poi.ooxml.util.POIXMLUnits;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.text.AnchorType;
import org.apache.poi.xddf.usermodel.text.TextHorizontalOverflow;
import org.apache.poi.xddf.usermodel.text.TextVerticalType;
import org.openxmlformats.schemas.drawingml.x2006.main.CTHeaders;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableCellProperties;

/**
 * The properties of a DrawingML table cell, i.e. margins, text alignment,
 * fill and borders.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTableCellProperties {
    /**
     * The edges of a cell with line properties.
     *
     * @since 6.1.0
     */
    public enum Edge {
        LEFT, RIGHT, TOP, BOTTOM, TOP_LEFT_TO_BOTTOM_RIGHT, BOTTOM_LEFT_TO_TOP_RIGHT
    }

    private final CTTableCellProperties props;

    @Internal
    public XDDFTableCellProperties(CTTableCellProperties props) {
        this.props = props;
    }

    @Internal
    public static XDDFTableCellProperties of(CTTableCellProperties props) {
        return props == null ? null : new XDDFTableCellProperties(props);
    }

    @Internal
    public CTTableCellProperties getXmlObject() {
        return props;
    }

    public Long getLeftMargin() {
        return props.isSetMarL() ? POIXMLUnits.parseLength(props.xgetMarL()) : null;
    }

    /**
     * @param margin the left margin in EMUs
     */
    public void setLeftMargin(long margin) {
        props.setMarL(margin);
    }

    public void unsetLeftMargin() {
        if (props.isSetMarL()) {
            props.unsetMarL();
        }
    }

    public Long getRightMargin() {
        return props.isSetMarR() ? POIXMLUnits.parseLength(props.xgetMarR()) : null;
    }

    /**
     * @param margin the right margin in EMUs
     */
    public void setRightMargin(long margin) {
        props.setMarR(margin);
    }

    public void unsetRightMargin() {
        if (props.isSetMarR()) {
            props.unsetMarR();
        }
    }

    public Long getTopMargin() {
        return props.isSetMarT() ? POIXMLUnits.parseLength(props.xgetMarT()) : null;
    }

    /**
     * @param margin the top margin in EMUs
     */
    public void setTopMargin(long margin) {
        props.setMarT(margin);
    }

    public void unsetTopMargin() {
        if (props.isSetMarT()) {
            props.unsetMarT();
        }
    }

    public Long getBottomMargin() {
        return props.isSetMarB() ? POIXMLUnits.parseLength(props.xgetMarB()) : null;
    }

    /**
     * @param margin the bottom margin in EMUs
     */
    public void setBottomMargin(long margin) {
        props.setMarB(margin);
    }

    public void unsetBottomMargin() {
        if (props.isSetMarB()) {
            props.unsetMarB();
        }
    }

    public AnchorType getAnchor() {
        return props.isSetAnchor() ? AnchorType.valueOf(props.getAnchor()) : null;
    }

    public void setAnchor(AnchorType anchor) {
        if (anchor == null) {
            if (props.isSetAnchor()) {
                props.unsetAnchor();
            }
        } else {
            props.setAnchor(anchor.toOoxml());
        }
    }

    public TextVerticalType getTextDirection() {
        return props.isSetVert() ? TextVerticalType.valueOf(props.getVert()) : null;
    }

    public void setTextDirection(TextVerticalType direction) {
        if (direction == null) {
            if (props.isSetVert()) {
                props.unsetVert();
            }
        } else {
            props.setVert(direction.toOoxml());
        }
    }

    public XDDFFillProperties getFillProperties() {
        return XDDFFillChoice.get(props);
    }

    public void setFillProperties(XDDFFillProperties properties) {
        XDDFFillChoice.set(props, properties);
    }

    public XDDFLineProperties getLeftLineProperties() {
        return props.isSetLnL() ? new XDDFLineProperties(props.getLnL()) : null;
    }

    public XDDFLineProperties getOrCreateLeftLineProperties() {
        return new XDDFLineProperties(props.isSetLnL() ? props.getLnL() : props.addNewLnL());
    }

    public void unsetLeftLineProperties() {
        if (props.isSetLnL()) {
            props.unsetLnL();
        }
    }

    public XDDFLineProperties getRightLineProperties() {
        return props.isSetLnR() ? new XDDFLineProperties(props.getLnR()) : null;
    }

    public XDDFLineProperties getOrCreateRightLineProperties() {
        return new XDDFLineProperties(props.isSetLnR() ? props.getLnR() : props.addNewLnR());
    }

    public void unsetRightLineProperties() {
        if (props.isSetLnR()) {
            props.unsetLnR();
        }
    }

    public XDDFLineProperties getTopLineProperties() {
        return props.isSetLnT() ? new XDDFLineProperties(props.getLnT()) : null;
    }

    public XDDFLineProperties getOrCreateTopLineProperties() {
        return new XDDFLineProperties(props.isSetLnT() ? props.getLnT() : props.addNewLnT());
    }

    public void unsetTopLineProperties() {
        if (props.isSetLnT()) {
            props.unsetLnT();
        }
    }

    public XDDFLineProperties getBottomLineProperties() {
        return props.isSetLnB() ? new XDDFLineProperties(props.getLnB()) : null;
    }

    public XDDFLineProperties getOrCreateBottomLineProperties() {
        return new XDDFLineProperties(props.isSetLnB() ? props.getLnB() : props.addNewLnB());
    }

    public void unsetBottomLineProperties() {
        if (props.isSetLnB()) {
            props.unsetLnB();
        }
    }

    /**
     * @param edge the cell edge
     * @return the line properties of the edge, or null if unset
     * @since 6.1.0
     */
    public XDDFLineProperties getLineProperties(Edge edge) {
        return switch (edge) {
            case LEFT -> getLeftLineProperties();
            case RIGHT -> getRightLineProperties();
            case TOP -> getTopLineProperties();
            case BOTTOM -> getBottomLineProperties();
            case TOP_LEFT_TO_BOTTOM_RIGHT -> getTopLeftToBottomRightLineProperties();
            case BOTTOM_LEFT_TO_TOP_RIGHT -> getBottomLeftToTopRightLineProperties();
        };
    }

    /**
     * @param edge the cell edge
     * @return the line properties of the edge, creating them if necessary
     * @since 6.1.0
     */
    public XDDFLineProperties getOrCreateLineProperties(Edge edge) {
        return switch (edge) {
            case LEFT -> getOrCreateLeftLineProperties();
            case RIGHT -> getOrCreateRightLineProperties();
            case TOP -> getOrCreateTopLineProperties();
            case BOTTOM -> getOrCreateBottomLineProperties();
            case TOP_LEFT_TO_BOTTOM_RIGHT -> getOrCreateTopLeftToBottomRightLineProperties();
            case BOTTOM_LEFT_TO_TOP_RIGHT -> getOrCreateBottomLeftToTopRightLineProperties();
        };
    }

    /**
     * @param edge the cell edge
     * @since 6.1.0
     */
    public void removeLineProperties(Edge edge) {
        switch (edge) {
            case LEFT -> unsetLeftLineProperties();
            case RIGHT -> unsetRightLineProperties();
            case TOP -> unsetTopLineProperties();
            case BOTTOM -> unsetBottomLineProperties();
            case TOP_LEFT_TO_BOTTOM_RIGHT -> unsetTopLeftToBottomRightLineProperties();
            case BOTTOM_LEFT_TO_TOP_RIGHT -> unsetBottomLeftToTopRightLineProperties();
        }
    }

    /**
     * @return the 3D properties of this cell, or null if none are set
     * @since 6.1.0
     */
    public XDDFCell3D getCell3D() {
        return XDDFCell3D.of(props.getCell3D());
    }

    /**
     * @return the 3D properties of this cell, creating them if necessary
     * @since 6.1.0
     */
    public XDDFCell3D getOrCreateCell3D() {
        return XDDFCell3D.of(props.isSetCell3D() ? props.getCell3D() : props.addNewCell3D());
    }

    /**
     * @since 6.1.0
     */
    public void unsetCell3D() {
        if (props.isSetCell3D()) {
            props.unsetCell3D();
        }
    }

    /**
     * @since 6.1.0
     */
    public XDDFLineProperties getTopLeftToBottomRightLineProperties() {
        return props.isSetLnTlToBr() ? new XDDFLineProperties(props.getLnTlToBr()) : null;
    }

    /**
     * @since 6.1.0
     */
    public XDDFLineProperties getOrCreateTopLeftToBottomRightLineProperties() {
        return new XDDFLineProperties(props.isSetLnTlToBr() ? props.getLnTlToBr() : props.addNewLnTlToBr());
    }

    /**
     * @since 6.1.0
     */
    public void unsetTopLeftToBottomRightLineProperties() {
        if (props.isSetLnTlToBr()) {
            props.unsetLnTlToBr();
        }
    }

    /**
     * @since 6.1.0
     */
    public XDDFLineProperties getBottomLeftToTopRightLineProperties() {
        return props.isSetLnBlToTr() ? new XDDFLineProperties(props.getLnBlToTr()) : null;
    }

    /**
     * @since 6.1.0
     */
    public XDDFLineProperties getOrCreateBottomLeftToTopRightLineProperties() {
        return new XDDFLineProperties(props.isSetLnBlToTr() ? props.getLnBlToTr() : props.addNewLnBlToTr());
    }

    /**
     * @since 6.1.0
     */
    public void unsetBottomLeftToTopRightLineProperties() {
        if (props.isSetLnBlToTr()) {
            props.unsetLnBlToTr();
        }
    }

    /**
     * @return whether the text is centered horizontally in the cell, or null if unset
     * @since 6.1.0
     */
    public Boolean isAnchorCentered() {
        return props.isSetAnchorCtr() ? props.getAnchorCtr() : null;
    }

    /**
     * @since 6.1.0
     */
    public void setAnchorCentered(Boolean anchorCentered) {
        if (anchorCentered == null) {
            if (props.isSetAnchorCtr()) {
                props.unsetAnchorCtr();
            }
        } else {
            props.setAnchorCtr(anchorCentered);
        }
    }

    /**
     * @since 6.1.0
     */
    public TextHorizontalOverflow getHorizontalOverflow() {
        return props.isSetHorzOverflow() ? TextHorizontalOverflow.valueOf(props.getHorzOverflow()) : null;
    }

    /**
     * @since 6.1.0
     */
    public void setHorizontalOverflow(TextHorizontalOverflow overflow) {
        if (overflow == null) {
            if (props.isSetHorzOverflow()) {
                props.unsetHorzOverflow();
            }
        } else {
            props.setHorzOverflow(overflow.toOoxml());
        }
    }

    /**
     * @return the header cells of this cell, never null
     * @since 6.1.0
     */
    public List<String> getHeaders() {
        return props.isSetHeaders()
            ? Arrays.asList(props.getHeaders().getHeaderArray())
            : Collections.emptyList();
    }

    /**
     * @since 6.1.0
     */
    public XDDFExtensionList getExtensionList() {
        return XDDFExtensionListSupport.get(props.isSetExtLst(), props::getExtLst);
    }

    /**
     * @since 6.1.0
     */
    public XDDFExtensionList getOrCreateExtensionList() {
        return XDDFExtensionListSupport.getOrCreate(props.isSetExtLst(), props::getExtLst, props::addNewExtLst);
    }

    /**
     * @since 6.1.0
     */
    public void setExtensionList(XDDFExtensionList list) {
        XDDFExtensionListSupport.set(list, props.isSetExtLst(), props::getExtLst, props::addNewExtLst,
            props::unsetExtLst);
    }

    /**
     * @since 6.1.0
     */
    public void removeExtensionList() {
        XDDFExtensionListSupport.remove(props.isSetExtLst(), props::unsetExtLst);
    }

    /**
     * Replaces the header cells of this cell.
     *
     * @param headers the headers, or null to remove the headers element
     * @since 6.1.0
     */
    public void setHeaders(List<String> headers) {
        if (headers == null) {
            if (props.isSetHeaders()) {
                props.unsetHeaders();
            }
        } else {
            CTHeaders h = props.isSetHeaders() ? props.getHeaders() : props.addNewHeaders();
            h.setHeaderArray(headers.toArray(new String[0]));
        }
    }
}
