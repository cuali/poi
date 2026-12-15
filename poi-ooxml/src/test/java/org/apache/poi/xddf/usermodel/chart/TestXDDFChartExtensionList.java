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

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import javax.xml.namespace.QName;

import org.apache.poi.ooxml.MicrosoftNamespaces;
import org.apache.xmlbeans.XmlObject;
import org.junit.jupiter.api.Test;
import com.microsoft.schemas.office.drawing.x2012.chart.CTSeriesDataLabelsRange;
import com.microsoft.schemas.office.drawing.x2012.chart.DatalabelsRangeDocument;

class TestXDDFChartExtensionList {

    @Test
    void getXmlObject() {
        // minimal test to include generated classes in poi-ooxml-lite
        XDDFChartExtensionList list = new XDDFChartExtensionList();
        assertNotNull(list.getXmlObject());

        XDDFChartExtensionList list2 = new XDDFChartExtensionList(list.getXmlObject());
        assertEquals(list.getXmlObject(), list2.getXmlObject());
    }

    private static final QName DATALABELS_RANGE = new QName(
        MicrosoftNamespaces.NS_DRAWING_2012_CHART, "datalabelsRange");

    @Test
    void findAndCreateExtensionContent() {
        XDDFChartExtensionList list = new XDDFChartExtensionList();
        assertTrue(list.findExtensionContent(DATALABELS_RANGE).isEmpty());
        assertTrue(list.findExtension(DATALABELS_RANGE).isEmpty());

        var prototype = DatalabelsRangeDocument.Factory.newInstance().addNewDatalabelsRange();
        prototype.setF("Sheet1!$B$2:$B$5");
        XmlObject content = list.getOrCreateExtensionContent(DATALABELS_RANGE, "http://example.com/ext", prototype);

        assertTrue(content instanceof CTSeriesDataLabelsRange);
        assertEquals("Sheet1!$B$2:$B$5", ((CTSeriesDataLabelsRange) content).getF());
        assertTrue(list.findExtension(DATALABELS_RANGE).isPresent());
        assertEquals(content, list.findExtensionContent(DATALABELS_RANGE).orElseThrow());
        assertEquals(1, list.getExtensions().size());

        // removing the content leaves the (now empty) extension in place
        assertTrue(list.removeExtensionContent(DATALABELS_RANGE));
        assertTrue(list.findExtensionContent(DATALABELS_RANGE).isEmpty());
        assertEquals(1, list.getExtensions().size());
        assertFalse(list.removeExtensionContent(DATALABELS_RANGE));

        // removing the extension removes it from the list, the empty one is kept
        list.getOrCreateExtensionContent(DATALABELS_RANGE, "http://example.com/ext", prototype);
        assertEquals(2, list.getExtensions().size());
        assertTrue(list.removeExtension(DATALABELS_RANGE));
        assertEquals(1, list.getExtensions().size());
        assertFalse(list.removeExtension(DATALABELS_RANGE));
    }

    @Test
    void getOrCreateExtensionContentRequiresMatchingPrototype() {
        XDDFChartExtensionList list = new XDDFChartExtensionList();
        var prototype = DatalabelsRangeDocument.Factory.newInstance().addNewDatalabelsRange();

        QName otherName = new QName(MicrosoftNamespaces.NS_DRAWING_2012_CHART, "showDataLabelsRange");
        assertThrows(IllegalStateException.class,
            () -> list.getOrCreateExtensionContent(otherName, "http://example.com/ext", prototype));

        // the prototype content was inserted under its real name
        assertTrue(list.findExtensionContent(DATALABELS_RANGE).isPresent());
        assertTrue(list.findExtensionContent(otherName).isEmpty());
    }

}
