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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTUpDownBar;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTUpDownBars;

/**
 * The up/down bars of a stock or line chart.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFUpDownBars {
    private final CTUpDownBars bars;

    @Internal
    public XDDFUpDownBars(CTUpDownBars bars) {
        this.bars = bars;
    }

    @Internal
    public static XDDFUpDownBars of(CTUpDownBars bars) {
        return bars == null ? null : new XDDFUpDownBars(bars);
    }

    @Internal
    public CTUpDownBars getXmlObject() {
        return bars;
    }

    /**
     * @return the gap width as percentage, or null if unset
     */
    public Integer getGapWidth() {
        if (!bars.isSetGapWidth() || bars.getGapWidth().xgetVal() == null) {
            return null;
        }
        String value = bars.getGapWidth().xgetVal().getStringValue();
        return Integer.valueOf(value.endsWith("%") ? value.substring(0, value.length() - 1) : value);
    }

    /**
     * @param percent the gap width as percentage, or null to unset
     */
    public void setGapWidth(Integer percent) {
        if (percent == null) {
            if (bars.isSetGapWidth()) {
                bars.unsetGapWidth();
            }
        } else {
            (bars.isSetGapWidth() ? bars.getGapWidth() : bars.addNewGapWidth()).setVal(percent + "%");
        }
    }

    public XDDFShapeProperties getUpBarsShapeProperties() {
        CTUpDownBar upBars = bars.isSetUpBars() ? bars.getUpBars() : null;
        return upBars != null && upBars.isSetSpPr() ? new XDDFShapeProperties(upBars.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateUpBarsShapeProperties() {
        CTUpDownBar upBars = bars.isSetUpBars() ? bars.getUpBars() : bars.addNewUpBars();
        return new XDDFShapeProperties(upBars.isSetSpPr() ? upBars.getSpPr() : upBars.addNewSpPr());
    }

    public XDDFShapeProperties getDownBarsShapeProperties() {
        CTUpDownBar downBars = bars.isSetDownBars() ? bars.getDownBars() : null;
        return downBars != null && downBars.isSetSpPr() ? new XDDFShapeProperties(downBars.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateDownBarsShapeProperties() {
        CTUpDownBar downBars = bars.isSetDownBars() ? bars.getDownBars() : bars.addNewDownBars();
        return new XDDFShapeProperties(downBars.isSetSpPr() ? downBars.getSpPr() : downBars.addNewSpPr());
    }
}
