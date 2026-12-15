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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPageMargins;

/**
 * The page margins of a printed chart, measured in inches.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFPageMargins {
    private final CTPageMargins margins;

    @Internal
    public XDDFPageMargins(CTPageMargins margins) {
        this.margins = margins;
    }

    @Internal
    public static XDDFPageMargins of(CTPageMargins margins) {
        return margins == null ? null : new XDDFPageMargins(margins);
    }

    @Internal
    public CTPageMargins getXmlObject() {
        return margins;
    }

    public double getLeft() {
        return margins.getL();
    }

    public void setLeft(double left) {
        margins.setL(left);
    }

    public double getRight() {
        return margins.getR();
    }

    public void setRight(double right) {
        margins.setR(right);
    }

    public double getTop() {
        return margins.getT();
    }

    public void setTop(double top) {
        margins.setT(top);
    }

    public double getBottom() {
        return margins.getB();
    }

    public void setBottom(double bottom) {
        margins.setB(bottom);
    }

    public double getHeader() {
        return margins.getHeader();
    }

    public void setHeader(double header) {
        margins.setHeader(header);
    }

    public double getFooter() {
        return margins.getFooter();
    }

    public void setFooter(double footer) {
        margins.setFooter(footer);
    }
}
