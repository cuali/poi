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
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbls;

class TestXDDFDataLabels {

    @Test
    void dataLabelsRange() {
        CTDLbls xml = CTDLbls.Factory.newInstance();
        XDDFDataLabels labels = XDDFDataLabels.of(xml);
        assertNotNull(labels);

        // reading must not create an extension list
        assertNull(labels.getExtensionList());
        assertNull(labels.getDataLabelsRange());
        assertNull(labels.getShowDataLabelsRange());
        assertFalse(xml.isSetExtLst());

        XDDFDataLabelsRange range = labels.getOrCreateDataLabelsRange("http://example.com/ext");
        range.setFormula("Sheet1!$B$2:$B$5");
        assertEquals("Sheet1!$B$2:$B$5", labels.getDataLabelsRange().getFormula());

        // a second call reuses the existing extension
        assertEquals(range.getXmlObject(), labels.getOrCreateDataLabelsRange("http://example.com/other").getXmlObject());
        assertEquals(1, labels.getExtensionList().getExtensions().size());

        labels.setShowDataLabelsRange(Boolean.TRUE, "http://example.com/ext");
        assertEquals(Boolean.TRUE, labels.getShowDataLabelsRange());
        labels.setShowDataLabelsRange(Boolean.FALSE, "http://example.com/ext");
        assertEquals(Boolean.FALSE, labels.getShowDataLabelsRange());

        // unsetting one extension element keeps the other one
        labels.setShowDataLabelsRange(null, "http://example.com/ext");
        assertNull(labels.getShowDataLabelsRange());
        assertNotNull(labels.getDataLabelsRange());

        assertTrue(labels.removeDataLabelsRange());
        assertNull(labels.getDataLabelsRange());
        assertFalse(labels.removeDataLabelsRange());
    }
}
