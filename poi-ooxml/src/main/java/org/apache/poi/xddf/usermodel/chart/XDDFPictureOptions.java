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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPictureOptions;

/**
 * The picture options of a data point or series, used for picture fills.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFPictureOptions {
    private final CTPictureOptions options;

    @Internal
    public XDDFPictureOptions(CTPictureOptions options) {
        this.options = options;
    }

    @Internal
    public static XDDFPictureOptions of(CTPictureOptions options) {
        return options == null ? null : new XDDFPictureOptions(options);
    }

    @Internal
    public CTPictureOptions getXmlObject() {
        return options;
    }

    public Boolean getApplyToFront() {
        return options.isSetApplyToFront() ? options.getApplyToFront().getVal() : null;
    }

    public void setApplyToFront(Boolean apply) {
        if (apply == null) {
            if (options.isSetApplyToFront()) {
                options.unsetApplyToFront();
            }
        } else {
            (options.isSetApplyToFront() ? options.getApplyToFront() : options.addNewApplyToFront()).setVal(apply);
        }
    }

    public Boolean getApplyToSides() {
        return options.isSetApplyToSides() ? options.getApplyToSides().getVal() : null;
    }

    public void setApplyToSides(Boolean apply) {
        if (apply == null) {
            if (options.isSetApplyToSides()) {
                options.unsetApplyToSides();
            }
        } else {
            (options.isSetApplyToSides() ? options.getApplyToSides() : options.addNewApplyToSides()).setVal(apply);
        }
    }

    public Boolean getApplyToEnd() {
        return options.isSetApplyToEnd() ? options.getApplyToEnd().getVal() : null;
    }

    public void setApplyToEnd(Boolean apply) {
        if (apply == null) {
            if (options.isSetApplyToEnd()) {
                options.unsetApplyToEnd();
            }
        } else {
            (options.isSetApplyToEnd() ? options.getApplyToEnd() : options.addNewApplyToEnd()).setVal(apply);
        }
    }

    public PictureFormat getPictureFormat() {
        return options.isSetPictureFormat() && options.getPictureFormat().xgetVal() != null
            ? PictureFormat.valueOf(options.getPictureFormat().getVal())
            : null;
    }

    public void setPictureFormat(PictureFormat format) {
        if (format == null) {
            if (options.isSetPictureFormat()) {
                options.unsetPictureFormat();
            }
        } else {
            (options.isSetPictureFormat() ? options.getPictureFormat() : options.addNewPictureFormat())
                .setVal(format.underlying);
        }
    }

    public Double getPictureStackUnit() {
        return options.isSetPictureStackUnit() ? options.getPictureStackUnit().getVal() : null;
    }

    public void setPictureStackUnit(Double unit) {
        if (unit == null) {
            if (options.isSetPictureStackUnit()) {
                options.unsetPictureStackUnit();
            }
        } else {
            (options.isSetPictureStackUnit() ? options.getPictureStackUnit() : options.addNewPictureStackUnit())
                .setVal(unit);
        }
    }
}
