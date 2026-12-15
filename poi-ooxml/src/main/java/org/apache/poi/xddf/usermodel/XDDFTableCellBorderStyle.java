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
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableCellBorderStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTThemeableLineStyle;

/**
 * The border style of a table cell, as defined in a table style.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTableCellBorderStyle {
    /**
     * The edges of a cell border style.
     */
    public enum Edge {
        left, right, top, bottom, insideH, insideV, tl2br, tr2bl
    }

    private final CTTableCellBorderStyle border;

    @Internal
    public XDDFTableCellBorderStyle(CTTableCellBorderStyle border) {
        this.border = border;
    }

    @Internal
    public static XDDFTableCellBorderStyle of(CTTableCellBorderStyle border) {
        return border == null ? null : new XDDFTableCellBorderStyle(border);
    }

    @Internal
    public CTTableCellBorderStyle getXmlObject() {
        return border;
    }

    /**
     * @param edge the border edge
     * @return the line style of the edge, or null if unset
     */
    public XDDFThemeableLineStyle getEdge(Edge edge) {
        return XDDFThemeableLineStyle.of(getCTEdge(edge));
    }

    /**
     * @param edge the border edge
     * @return the line style of the edge, creating it if necessary
     */
    public XDDFThemeableLineStyle getOrCreateEdge(Edge edge) {
        CTThemeableLineStyle style = getCTEdge(edge);
        if (style == null) {
            style = switch (edge) {
                case left -> border.isSetLeft() ? border.getLeft() : border.addNewLeft();
                case right -> border.isSetRight() ? border.getRight() : border.addNewRight();
                case top -> border.isSetTop() ? border.getTop() : border.addNewTop();
                case bottom -> border.isSetBottom() ? border.getBottom() : border.addNewBottom();
                case insideH -> border.isSetInsideH() ? border.getInsideH() : border.addNewInsideH();
                case insideV -> border.isSetInsideV() ? border.getInsideV() : border.addNewInsideV();
                case tl2br -> border.isSetTl2Br() ? border.getTl2Br() : border.addNewTl2Br();
                case tr2bl -> border.isSetTr2Bl() ? border.getTr2Bl() : border.addNewTr2Bl();
            };
        }
        return XDDFThemeableLineStyle.of(style);
    }

    /**
     * @param edge the border edge
     */
    public void unsetEdge(Edge edge) {
        switch (edge) {
            case left -> { if (border.isSetLeft()) border.unsetLeft(); }
            case right -> { if (border.isSetRight()) border.unsetRight(); }
            case top -> { if (border.isSetTop()) border.unsetTop(); }
            case bottom -> { if (border.isSetBottom()) border.unsetBottom(); }
            case insideH -> { if (border.isSetInsideH()) border.unsetInsideH(); }
            case insideV -> { if (border.isSetInsideV()) border.unsetInsideV(); }
            case tl2br -> { if (border.isSetTl2Br()) border.unsetTl2Br(); }
            case tr2bl -> { if (border.isSetTr2Bl()) border.unsetTr2Bl(); }
        }
    }

    private CTThemeableLineStyle getCTEdge(Edge edge) {
        return switch (edge) {
            case left -> border.getLeft();
            case right -> border.getRight();
            case top -> border.getTop();
            case bottom -> border.getBottom();
            case insideH -> border.getInsideH();
            case insideV -> border.getInsideV();
            case tl2br -> border.getTl2Br();
            case tr2bl -> border.getTr2Bl();
        };
    }

    public XDDFExtensionList getExtensionList() {
        return border.isSetExtLst() ? new XDDFExtensionList(border.getExtLst()) : null;
    }

    public XDDFExtensionList getOrCreateExtensionList() {
        return new XDDFExtensionList(border.isSetExtLst() ? border.getExtLst() : border.addNewExtLst());
    }
}
