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

import java.util.Arrays;
import java.util.List;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.text.TextContainer;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTrendline;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTTrendlineType;

/**
 * A trendline of a chart series.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTrendline {
    private final CTTrendline trendline;
    private final TextContainer parent;

    @Internal
    public XDDFTrendline(CTTrendline trendline) {
        this(trendline, null);
    }

    @Internal
    public XDDFTrendline(CTTrendline trendline, TextContainer parent) {
        this.trendline = trendline;
        this.parent = parent;
    }

    @Internal
    public static XDDFTrendline of(CTTrendline trendline) {
        return of(trendline, null);
    }

    @Internal
    public static XDDFTrendline of(CTTrendline trendline, TextContainer parent) {
        return trendline == null ? null : new XDDFTrendline(trendline, parent);
    }

    /**
     * Wraps the trendlines of a chart element.
     *
     * @param trendlines the trendlines
     * @param parent the parent text container, may be null
     * @return the wrapped trendlines
     */
    static List<XDDFTrendline> list(CTTrendline[] trendlines, TextContainer parent) {
        return Arrays.stream(trendlines).map(trendline -> of(trendline, parent)).toList();
    }

    @Internal
    public CTTrendline getXmlObject() {
        return trendline;
    }

    public String getName() {
        return trendline.isSetName() ? trendline.getName() : null;
    }

    public void setName(String name) {
        if (name == null) {
            if (trendline.isSetName()) {
                trendline.unsetName();
            }
        } else {
            trendline.setName(name);
        }
    }

    public XDDFShapeProperties getShapeProperties() {
        return trendline.isSetSpPr() ? new XDDFShapeProperties(trendline.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(trendline.isSetSpPr()
            ? trendline.getSpPr()
            : trendline.addNewSpPr());
    }

    public TrendlineType getType() {
        CTTrendlineType type = trendline.getTrendlineType();
        return type == null || type.xgetVal() == null ? null : TrendlineType.valueOf(type.getVal());
    }

    public void setType(TrendlineType type) {
        if (type == null) {
            throw new IllegalArgumentException("type must not be null");
        }
        (trendline.getTrendlineType() == null ? trendline.addNewTrendlineType() : trendline.getTrendlineType())
            .setVal(type.underlying);
    }

    public Short getPolynomialOrder() {
        return trendline.isSetOrder() ? trendline.getOrder().getVal() : null;
    }

    public void setPolynomialOrder(Short order) {
        if (order == null) {
            if (trendline.isSetOrder()) {
                trendline.unsetOrder();
            }
        } else {
            (trendline.isSetOrder() ? trendline.getOrder() : trendline.addNewOrder()).setVal(order);
        }
    }

    public Long getPeriod() {
        return trendline.isSetPeriod() ? trendline.getPeriod().getVal() : null;
    }

    public void setPeriod(Long period) {
        if (period == null) {
            if (trendline.isSetPeriod()) {
                trendline.unsetPeriod();
            }
        } else {
            (trendline.isSetPeriod() ? trendline.getPeriod() : trendline.addNewPeriod()).setVal(period);
        }
    }

    public Double getForward() {
        return trendline.isSetForward() ? trendline.getForward().getVal() : null;
    }

    public void setForward(Double forward) {
        if (forward == null) {
            if (trendline.isSetForward()) {
                trendline.unsetForward();
            }
        } else {
            (trendline.isSetForward() ? trendline.getForward() : trendline.addNewForward()).setVal(forward);
        }
    }

    public Double getBackward() {
        return trendline.isSetBackward() ? trendline.getBackward().getVal() : null;
    }

    public void setBackward(Double backward) {
        if (backward == null) {
            if (trendline.isSetBackward()) {
                trendline.unsetBackward();
            }
        } else {
            (trendline.isSetBackward() ? trendline.getBackward() : trendline.addNewBackward()).setVal(backward);
        }
    }

    public Double getIntercept() {
        return trendline.isSetIntercept() ? trendline.getIntercept().getVal() : null;
    }

    public void setIntercept(Double intercept) {
        if (intercept == null) {
            if (trendline.isSetIntercept()) {
                trendline.unsetIntercept();
            }
        } else {
            (trendline.isSetIntercept() ? trendline.getIntercept() : trendline.addNewIntercept()).setVal(intercept);
        }
    }

    public Boolean getDisplayEquation() {
        return trendline.isSetDispEq() ? trendline.getDispEq().getVal() : null;
    }

    public void setDisplayEquation(Boolean display) {
        if (display == null) {
            if (trendline.isSetDispEq()) {
                trendline.unsetDispEq();
            }
        } else {
            (trendline.isSetDispEq() ? trendline.getDispEq() : trendline.addNewDispEq()).setVal(display);
        }
    }

    public Boolean getDisplayRSquared() {
        return trendline.isSetDispRSqr() ? trendline.getDispRSqr().getVal() : null;
    }

    public void setDisplayRSquared(Boolean display) {
        if (display == null) {
            if (trendline.isSetDispRSqr()) {
                trendline.unsetDispRSqr();
            }
        } else {
            (trendline.isSetDispRSqr() ? trendline.getDispRSqr() : trendline.addNewDispRSqr()).setVal(display);
        }
    }

    /**
     * @return the label of this trendline, or null if unset
     */
    public XDDFTrendlineLabel getTrendlineLabel() {
        return XDDFTrendlineLabel.of(trendline.getTrendlineLbl(), parent);
    }

    /**
     * @return the label of this trendline, creating it if necessary
     */
    public XDDFTrendlineLabel getOrCreateTrendlineLabel() {
        return XDDFTrendlineLabel.of(trendline.isSetTrendlineLbl()
            ? trendline.getTrendlineLbl()
            : trendline.addNewTrendlineLbl(), parent);
    }

    /**
     * Removes the label of this trendline.
     */
    public void removeTrendlineLabel() {
        if (trendline.isSetTrendlineLbl()) {
            trendline.unsetTrendlineLbl();
        }
    }
}
