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

package org.apache.poi.xddf.usermodel.chart;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.text.TextContainer;
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDTable;

/**
 * The data table of a chart, showing the plotted values below the chart.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFDataTable {
    private final CTDTable table;
    private final TextContainer parent;

    @Internal
    public XDDFDataTable(CTDTable table) {
        this(table, null);
    }

    @Internal
    public XDDFDataTable(CTDTable table, TextContainer parent) {
        this.table = table;
        this.parent = parent;
    }

    @Internal
    public static XDDFDataTable of(CTDTable table) {
        return of(table, null);
    }

    @Internal
    public static XDDFDataTable of(CTDTable table, TextContainer parent) {
        return table == null ? null : new XDDFDataTable(table, parent);
    }

    @Internal
    public CTDTable getXmlObject() {
        return table;
    }

    public Boolean getShowHorizontalBorder() {
        return table.isSetShowHorzBorder() ? table.getShowHorzBorder().getVal() : null;
    }

    public void setShowHorizontalBorder(Boolean show) {
        if (show == null) {
            if (table.isSetShowHorzBorder()) {
                table.unsetShowHorzBorder();
            }
        } else {
            (table.isSetShowHorzBorder() ? table.getShowHorzBorder() : table.addNewShowHorzBorder()).setVal(show);
        }
    }

    public Boolean getShowVerticalBorder() {
        return table.isSetShowVertBorder() ? table.getShowVertBorder().getVal() : null;
    }

    public void setShowVerticalBorder(Boolean show) {
        if (show == null) {
            if (table.isSetShowVertBorder()) {
                table.unsetShowVertBorder();
            }
        } else {
            (table.isSetShowVertBorder() ? table.getShowVertBorder() : table.addNewShowVertBorder()).setVal(show);
        }
    }

    public Boolean getShowOutline() {
        return table.isSetShowOutline() ? table.getShowOutline().getVal() : null;
    }

    public void setShowOutline(Boolean show) {
        if (show == null) {
            if (table.isSetShowOutline()) {
                table.unsetShowOutline();
            }
        } else {
            (table.isSetShowOutline() ? table.getShowOutline() : table.addNewShowOutline()).setVal(show);
        }
    }

    public Boolean getShowKeys() {
        return table.isSetShowKeys() ? table.getShowKeys().getVal() : null;
    }

    public void setShowKeys(Boolean show) {
        if (show == null) {
            if (table.isSetShowKeys()) {
                table.unsetShowKeys();
            }
        } else {
            (table.isSetShowKeys() ? table.getShowKeys() : table.addNewShowKeys()).setVal(show);
        }
    }

    public XDDFShapeProperties getShapeProperties() {
        return table.isSetSpPr() ? new XDDFShapeProperties(table.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(table.isSetSpPr() ? table.getSpPr() : table.addNewSpPr());
    }

    public XDDFTextBody getTextProperties() {
        return table.isSetTxPr() ? new XDDFTextBody(parent, table.getTxPr()) : null;
    }

    public XDDFTextBody getOrCreateTextProperties() {
        return new XDDFTextBody(parent, table.isSetTxPr() ? table.getTxPr() : table.addNewTxPr());
    }
}
