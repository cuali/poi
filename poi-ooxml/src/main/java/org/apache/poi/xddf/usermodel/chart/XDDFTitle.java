/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */

package org.apache.poi.xddf.usermodel.chart;

import org.apache.poi.util.Beta;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.text.TextContainer;
import org.apache.poi.xddf.usermodel.text.XDDFRunProperties;
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTitle;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTx;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBody;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraph;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraphProperties;

/**
 * @since 4.0.1
 */
@Beta
public class XDDFTitle {
    private final CTTitle title;
    private final TextContainer parent;

    public XDDFTitle(TextContainer parent, CTTitle title) {
        this.parent = parent;
        this.title = title;
    }

    public XDDFTextBody getBody() {
        if (!title.isSetTx()) {
            title.addNewTx();
        }
        CTTx tx = title.getTx();
        if (tx.isSetStrRef()) {
            tx.unsetStrRef();
        }
        if (!tx.isSetRich()) {
            tx.addNewRich();
        }
        return new XDDFTextBody(parent, tx.getRich());
    }

    public void setText(String text) {
        if (text == null) {
            if (title.isSetTx()) {
                title.unsetTx();
            }
        } else{
            if (!title.isSetLayout()) {
                title.addNewLayout();
            }
            getBody().setText(text);
        }
    }

    public void setOverlay(Boolean overlay) {
        if (overlay == null) {
            if (title.isSetOverlay()) {
                title.unsetOverlay();
            }
        } else {
            if (title.isSetOverlay()) {
                title.getOverlay().setVal(overlay);
            } else {
                title.addNewOverlay().setVal(overlay);
            }
        }
    }

    /**
     * @return whether the title overlays the chart, or null if unset
     * @since 6.1.0
     */
    public Boolean getOverlay() {
        return title.isSetOverlay() ? title.getOverlay().getVal() : null;
    }

    /**
     * @return the layout of the title, or null if none is set
     * @since 6.1.0
     */
    public XDDFLayout getLayout() {
        return title.isSetLayout() ? new XDDFLayout(title.getLayout()) : null;
    }

    /**
     * @return the layout of the title, creating it if necessary
     * @since 6.1.0
     */
    public XDDFLayout getOrAddLayout() {
        return new XDDFLayout(title.isSetLayout() ? title.getLayout() : title.addNewLayout());
    }

    /**
     * Removes the layout from the title.
     *
     * @since 6.1.0
     */
    public void removeLayout() {
        if (title.isSetLayout()) {
            title.unsetLayout();
        }
    }

    /**
     * @return the shape properties of the title, or null if none are set
     * @since 6.1.0
     */
    public XDDFShapeProperties getShapeProperties() {
        return title.isSetSpPr() ? new XDDFShapeProperties(title.getSpPr()) : null;
    }

    /**
     * @return the shape properties of the title, creating them if necessary
     * @since 6.1.0
     */
    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(title.isSetSpPr() ? title.getSpPr() : title.addNewSpPr());
    }

    /**
     * Removes the shape properties from the title.
     *
     * @since 6.1.0
     */
    public void removeShapeProperties() {
        if (title.isSetSpPr()) {
            title.unsetSpPr();
        }
    }

    /**
     * @return the extension list of the title, or null if none is set
     * @since 6.1.0
     */
    public XDDFChartExtensionList getExtensionList() {
        return XDDFChartExtensionList.get(title.isSetExtLst(), title::getExtLst);
    }

    /**
     * @return the extension list of the title, creating it if necessary
     * @since 6.1.0
     */
    public XDDFChartExtensionList getOrCreateExtensionList() {
        return XDDFChartExtensionList.getOrCreate(title.isSetExtLst(), title::getExtLst, title::addNewExtLst);
    }

    /**
     * @param list the new extension list, or null to remove it
     * @since 6.1.0
     */
    public void setExtensionList(XDDFChartExtensionList list) {
        XDDFChartExtensionList.set(list, title.isSetExtLst(), title::getExtLst, title::addNewExtLst,
            title::unsetExtLst);
    }

    /**
     * Removes the extension list from the title.
     *
     * @since 6.1.0
     */
    public void removeExtensionList() {
        XDDFChartExtensionList.remove(title.isSetExtLst(), title::unsetExtLst);
    }

    /**
     * @since 4.1.2
     */
    public XDDFRunProperties getOrAddTextProperties() {
        CTTextBody text;
        if (title.isSetTxPr()) {
            text = title.getTxPr();
        } else {
            text = title.addNewTxPr();
        }
        return new XDDFRunProperties(getOrAddTextProperties(text));
    }

    private CTTextCharacterProperties getOrAddTextProperties(CTTextBody body) {
        CTTextCharacterProperties properties;
        if (body.getBodyPr() == null) {
            body.addNewBodyPr();
        }
        CTTextParagraph paragraph;
        if (body.sizeOfPArray() > 0) {
            paragraph = body.getPArray(0);
        } else {
            paragraph = body.addNewP();
        }
        CTTextParagraphProperties paraprops;
        if (paragraph.isSetPPr()) {
            paraprops = paragraph.getPPr();
        } else {
            paraprops = paragraph.addNewPPr();
        }
        if (paraprops.isSetDefRPr()) {
            properties = paraprops.getDefRPr();
        } else {
            properties = paraprops.addNewDefRPr();
        }
        return properties;
    }
}
