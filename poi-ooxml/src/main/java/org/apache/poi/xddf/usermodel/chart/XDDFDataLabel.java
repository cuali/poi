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
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLbl;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTDLblPos;

/**
 * The data label of a single data point.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFDataLabel {
    private final CTDLbl label;

    @Internal
    public XDDFDataLabel(CTDLbl label) {
        this.label = label;
    }

    @Internal
    public CTDLbl getXmlObject() {
        return label;
    }

    /**
     * @return the index of the data point this label applies to, or null if unset
     */
    public Long getIndex() {
        return label.getIdx() == null ? null : label.getIdx().getVal();
    }

    /**
     * @param index the index of the data point this label applies to
     */
    public void setIndex(long index) {
        (label.getIdx() == null ? label.addNewIdx() : label.getIdx()).setVal(index);
    }

    public Boolean getDelete() {
        return label.isSetDelete() ? label.getDelete().getVal() : null;
    }

    public void setDelete(Boolean delete) {
        if (delete == null) {
            if (label.isSetDelete()) {
                label.unsetDelete();
            }
        } else {
            (label.isSetDelete() ? label.getDelete() : label.addNewDelete()).setVal(delete);
        }
    }

    public DataLabelPosition getPosition() {
        return label.isSetDLblPos() ? DataLabelPosition.valueOf(label.getDLblPos().getVal()) : null;
    }

    public void setPosition(DataLabelPosition position) {
        if (position == null) {
            if (label.isSetDLblPos()) {
                label.unsetDLblPos();
            }
        } else {
            CTDLblPos pos = label.isSetDLblPos() ? label.getDLblPos() : label.addNewDLblPos();
            pos.setVal(position.underlying);
        }
    }

    public XDDFShapeProperties getShapeProperties() {
        return label.isSetSpPr() ? new XDDFShapeProperties(label.getSpPr()) : null;
    }

    public XDDFShapeProperties getOrCreateShapeProperties() {
        return new XDDFShapeProperties(label.isSetSpPr() ? label.getSpPr() : label.addNewSpPr());
    }

    public XDDFTextBody getTextProperties() {
        return label.isSetTxPr() ? new XDDFTextBody(null, label.getTxPr()) : null;
    }

    public XDDFTextBody getOrCreateTextProperties() {
        return new XDDFTextBody(null, label.isSetTxPr() ? label.getTxPr() : label.addNewTxPr());
    }
}
