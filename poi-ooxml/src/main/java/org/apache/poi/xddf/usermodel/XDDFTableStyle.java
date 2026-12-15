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
import org.openxmlformats.schemas.drawingml.x2006.main.CTTablePartStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyle;

/**
 * A table style, as defined in the table style list part of a presentation.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTableStyle {
    /**
     * The parts a table style can define, named like the corresponding OOXML elements.
     */
    public enum TablePart {
        wholeTbl, band1H, band2H, band1V, band2V, firstCol, lastCol, firstRow, lastRow, seCell, swCell, neCell, nwCell
    }

    private final CTTableStyle style;

    @Internal
    public XDDFTableStyle(CTTableStyle style) {
        this.style = style;
    }

    @Internal
    public static XDDFTableStyle of(CTTableStyle style) {
        return style == null ? null : new XDDFTableStyle(style);
    }

    /**
     * @since 6.1.0
     */
    public static XDDFTableStyle newInstance() {
        return new XDDFTableStyle(CTTableStyle.Factory.newInstance());
    }

    @Internal
    public CTTableStyle getXmlObject() {
        return style;
    }

    public String getStyleId() {
        return style.getStyleId();
    }

    public void setStyleId(String styleId) {
        style.setStyleId(styleId);
    }

    public String getStyleName() {
        return style.getStyleName();
    }

    public void setStyleName(String styleName) {
        style.setStyleName(styleName);
    }

    /**
     * @return the background style of the table, or null if none is set
     * @since 6.1.0
     */
    public XDDFTableBackgroundStyle getBackgroundStyle() {
        return XDDFTableBackgroundStyle.of(style.getTblBg());
    }

    /**
     * @return the background style of the table, creating it if necessary
     * @since 6.1.0
     */
    public XDDFTableBackgroundStyle getOrCreateBackgroundStyle() {
        return XDDFTableBackgroundStyle.of(style.isSetTblBg() ? style.getTblBg() : style.addNewTblBg());
    }

    /**
     * @since 6.1.0
     */
    public void unsetBackgroundStyle() {
        if (style.isSetTblBg()) {
            style.unsetTblBg();
        }
    }

    /**
     * @since 6.1.0
     */
    public XDDFExtensionList getExtensionList() {
        return XDDFExtensionListSupport.get(style.isSetExtLst(), style::getExtLst);
    }

    /**
     * @since 6.1.0
     */
    public XDDFExtensionList getOrCreateExtensionList() {
        return XDDFExtensionListSupport.getOrCreate(style.isSetExtLst(), style::getExtLst, style::addNewExtLst);
    }

    /**
     * @since 6.1.0
     */
    public void setExtensionList(XDDFExtensionList list) {
        XDDFExtensionListSupport.set(list, style.isSetExtLst(), style::getExtLst, style::addNewExtLst,
            style::unsetExtLst);
    }

    /**
     * @since 6.1.0
     */
    public void removeExtensionList() {
        XDDFExtensionListSupport.remove(style.isSetExtLst(), style::unsetExtLst);
    }

    /**
     * @param part the table part to read
     * @return the style of the given part, or null if none is defined
     */
    public XDDFTablePartStyle getPartStyle(TablePart part) {
        CTTablePartStyle partStyle = switch (part) {
            case band1H -> style.getBand1H();
            case band2H -> style.getBand2H();
            case band1V -> style.getBand1V();
            case band2V -> style.getBand2V();
            case firstCol -> style.getFirstCol();
            case lastCol -> style.getLastCol();
            case firstRow -> style.getFirstRow();
            case lastRow -> style.getLastRow();
            case seCell -> style.getSeCell();
            case swCell -> style.getSwCell();
            case neCell -> style.getNeCell();
            case nwCell -> style.getNwCell();
            case wholeTbl -> style.getWholeTbl();
        };
        return XDDFTablePartStyle.of(partStyle);
    }

    /**
     * @param part the table part to read or create
     * @return the style of the given part, creating it if none is defined
     * @since 6.1.0
     */
    public XDDFTablePartStyle getOrCreatePartStyle(TablePart part) {
        CTTablePartStyle partStyle = switch (part) {
            case band1H -> style.isSetBand1H() ? style.getBand1H() : style.addNewBand1H();
            case band2H -> style.isSetBand2H() ? style.getBand2H() : style.addNewBand2H();
            case band1V -> style.isSetBand1V() ? style.getBand1V() : style.addNewBand1V();
            case band2V -> style.isSetBand2V() ? style.getBand2V() : style.addNewBand2V();
            case firstCol -> style.isSetFirstCol() ? style.getFirstCol() : style.addNewFirstCol();
            case lastCol -> style.isSetLastCol() ? style.getLastCol() : style.addNewLastCol();
            case firstRow -> style.isSetFirstRow() ? style.getFirstRow() : style.addNewFirstRow();
            case lastRow -> style.isSetLastRow() ? style.getLastRow() : style.addNewLastRow();
            case seCell -> style.isSetSeCell() ? style.getSeCell() : style.addNewSeCell();
            case swCell -> style.isSetSwCell() ? style.getSwCell() : style.addNewSwCell();
            case neCell -> style.isSetNeCell() ? style.getNeCell() : style.addNewNeCell();
            case nwCell -> style.isSetNwCell() ? style.getNwCell() : style.addNewNwCell();
            case wholeTbl -> style.isSetWholeTbl() ? style.getWholeTbl() : style.addNewWholeTbl();
        };
        return XDDFTablePartStyle.of(partStyle);
    }

    /**
     * @param part the table part to remove
     * @since 6.1.0
     */
    public void unsetPartStyle(TablePart part) {
        switch (part) {
            case band1H -> { if (style.isSetBand1H()) style.unsetBand1H(); }
            case band2H -> { if (style.isSetBand2H()) style.unsetBand2H(); }
            case band1V -> { if (style.isSetBand1V()) style.unsetBand1V(); }
            case band2V -> { if (style.isSetBand2V()) style.unsetBand2V(); }
            case firstCol -> { if (style.isSetFirstCol()) style.unsetFirstCol(); }
            case lastCol -> { if (style.isSetLastCol()) style.unsetLastCol(); }
            case firstRow -> { if (style.isSetFirstRow()) style.unsetFirstRow(); }
            case lastRow -> { if (style.isSetLastRow()) style.unsetLastRow(); }
            case seCell -> { if (style.isSetSeCell()) style.unsetSeCell(); }
            case swCell -> { if (style.isSetSwCell()) style.unsetSwCell(); }
            case neCell -> { if (style.isSetNeCell()) style.unsetNeCell(); }
            case nwCell -> { if (style.isSetNwCell()) style.unsetNwCell(); }
            case wholeTbl -> { if (style.isSetWholeTbl()) style.unsetWholeTbl(); }
        }
    }
}
