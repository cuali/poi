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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPivotSource;

/**
 * The pivot source of a chart, linking it to a pivot table.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFPivotSource {
    private final CTPivotSource source;

    @Internal
    public XDDFPivotSource(CTPivotSource source) {
        this.source = source;
    }

    @Internal
    public static XDDFPivotSource of(CTPivotSource source) {
        return source == null ? null : new XDDFPivotSource(source);
    }

    @Internal
    public CTPivotSource getXmlObject() {
        return source;
    }

    public String getName() {
        return source.getName();
    }

    public void setName(String name) {
        source.setName(name);
    }

    public Long getFormatId() {
        return source.getFmtId() == null ? null : source.getFmtId().getVal();
    }

    public void setFormatId(Long formatId) {
        if (formatId != null) {
            (source.getFmtId() == null ? source.addNewFmtId() : source.getFmtId()).setVal(formatId);
        }
    }
}
