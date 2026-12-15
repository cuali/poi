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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTHeaderFooter;

/**
 * The header and footer of a printed chart.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFHeaderFooter {
    private final CTHeaderFooter headerFooter;

    @Internal
    public XDDFHeaderFooter(CTHeaderFooter headerFooter) {
        this.headerFooter = headerFooter;
    }

    @Internal
    public static XDDFHeaderFooter of(CTHeaderFooter headerFooter) {
        return headerFooter == null ? null : new XDDFHeaderFooter(headerFooter);
    }

    @Internal
    public CTHeaderFooter getXmlObject() {
        return headerFooter;
    }

    public Boolean getAlignWithMargins() {
        return headerFooter.isSetAlignWithMargins() ? headerFooter.getAlignWithMargins() : null;
    }

    public void setAlignWithMargins(Boolean align) {
        if (align == null) {
            if (headerFooter.isSetAlignWithMargins()) {
                headerFooter.unsetAlignWithMargins();
            }
        } else {
            headerFooter.setAlignWithMargins(align);
        }
    }

    public Boolean getDifferentOddEven() {
        return headerFooter.isSetDifferentOddEven() ? headerFooter.getDifferentOddEven() : null;
    }

    public void setDifferentOddEven(Boolean different) {
        if (different == null) {
            if (headerFooter.isSetDifferentOddEven()) {
                headerFooter.unsetDifferentOddEven();
            }
        } else {
            headerFooter.setDifferentOddEven(different);
        }
    }

    public Boolean getDifferentFirst() {
        return headerFooter.isSetDifferentFirst() ? headerFooter.getDifferentFirst() : null;
    }

    public void setDifferentFirst(Boolean different) {
        if (different == null) {
            if (headerFooter.isSetDifferentFirst()) {
                headerFooter.unsetDifferentFirst();
            }
        } else {
            headerFooter.setDifferentFirst(different);
        }
    }

    public String getOddHeader() {
        return headerFooter.isSetOddHeader() ? headerFooter.getOddHeader() : null;
    }

    public void setOddHeader(String header) {
        if (header == null) {
            if (headerFooter.isSetOddHeader()) {
                headerFooter.unsetOddHeader();
            }
        } else {
            headerFooter.setOddHeader(header);
        }
    }

    public String getOddFooter() {
        return headerFooter.isSetOddFooter() ? headerFooter.getOddFooter() : null;
    }

    public void setOddFooter(String footer) {
        if (footer == null) {
            if (headerFooter.isSetOddFooter()) {
                headerFooter.unsetOddFooter();
            }
        } else {
            headerFooter.setOddFooter(footer);
        }
    }

    public String getEvenHeader() {
        return headerFooter.isSetEvenHeader() ? headerFooter.getEvenHeader() : null;
    }

    public void setEvenHeader(String header) {
        if (header == null) {
            if (headerFooter.isSetEvenHeader()) {
                headerFooter.unsetEvenHeader();
            }
        } else {
            headerFooter.setEvenHeader(header);
        }
    }

    public String getEvenFooter() {
        return headerFooter.isSetEvenFooter() ? headerFooter.getEvenFooter() : null;
    }

    public void setEvenFooter(String footer) {
        if (footer == null) {
            if (headerFooter.isSetEvenFooter()) {
                headerFooter.unsetEvenFooter();
            }
        } else {
            headerFooter.setEvenFooter(footer);
        }
    }

    public String getFirstHeader() {
        return headerFooter.isSetFirstHeader() ? headerFooter.getFirstHeader() : null;
    }

    public void setFirstHeader(String header) {
        if (header == null) {
            if (headerFooter.isSetFirstHeader()) {
                headerFooter.unsetFirstHeader();
            }
        } else {
            headerFooter.setFirstHeader(header);
        }
    }

    public String getFirstFooter() {
        return headerFooter.isSetFirstFooter() ? headerFooter.getFirstFooter() : null;
    }

    public void setFirstFooter(String footer) {
        if (footer == null) {
            if (headerFooter.isSetFirstFooter()) {
                headerFooter.unsetFirstFooter();
            }
        } else {
            headerFooter.setFirstFooter(footer);
        }
    }
}
