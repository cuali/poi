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

import javax.xml.namespace.QName;

import org.apache.poi.ooxml.MicrosoftNamespaces;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTStrData;

import com.microsoft.schemas.office.drawing.x2012.chart.CTSeriesDataLabelsRange;

/**
 * A range of cells whose values are used as data labels, carried as a
 * {@code c15:datalabelsRange} extension of the data labels.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFDataLabelsRange {
    static final QName ELEMENT_QNAME = new QName(
        MicrosoftNamespaces.NS_DRAWING_2012_CHART, "datalabelsRange");

    private final CTSeriesDataLabelsRange range;

    @Internal
    public XDDFDataLabelsRange(CTSeriesDataLabelsRange range) {
        this.range = range;
    }

    @Internal
    public static XDDFDataLabelsRange of(XmlObject content) {
        return content instanceof CTSeriesDataLabelsRange range ? new XDDFDataLabelsRange(range) : null;
    }

    @Internal
    public CTSeriesDataLabelsRange getXmlObject() {
        return range;
    }

    /**
     * @return the formula referencing the range of cells
     */
    public String getFormula() {
        return range.getF();
    }

    public void setFormula(String formula) {
        range.setF(formula);
    }

    /**
     * @return the cached range values, or null if not set
     */
    @Internal
    public CTStrData getCache() {
        return range.isSetDlblRangeCache() ? range.getDlblRangeCache() : null;
    }

    @Internal
    public CTStrData getOrCreateCache() {
        return range.isSetDlblRangeCache() ? range.getDlblRangeCache() : range.addNewDlblRangeCache();
    }
}
