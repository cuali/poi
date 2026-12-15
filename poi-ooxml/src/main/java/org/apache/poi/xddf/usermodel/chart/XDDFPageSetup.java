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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPageSetup;

/**
 * The page setup of a printed chart.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFPageSetup {
    private final CTPageSetup setup;

    @Internal
    public XDDFPageSetup(CTPageSetup setup) {
        this.setup = setup;
    }

    @Internal
    public static XDDFPageSetup of(CTPageSetup setup) {
        return setup == null ? null : new XDDFPageSetup(setup);
    }

    @Internal
    public CTPageSetup getXmlObject() {
        return setup;
    }

    /**
     * @return the paper size as defined by {@code ST_PaperSize}, or null if unset
     */
    public Long getPaperSize() {
        return setup.isSetPaperSize() ? setup.getPaperSize() : null;
    }

    /**
     * @param paperSize the paper size as defined by {@code ST_PaperSize}, or null to unset
     */
    public void setPaperSize(Long paperSize) {
        if (paperSize == null) {
            if (setup.isSetPaperSize()) {
                setup.unsetPaperSize();
            }
        } else {
            setup.setPaperSize(paperSize);
        }
    }

    public String getPaperHeight() {
        return setup.isSetPaperHeight() ? setup.getPaperHeight() : null;
    }

    public void setPaperHeight(String paperHeight) {
        if (paperHeight == null) {
            if (setup.isSetPaperHeight()) {
                setup.unsetPaperHeight();
            }
        } else {
            setup.setPaperHeight(paperHeight);
        }
    }

    public String getPaperWidth() {
        return setup.isSetPaperWidth() ? setup.getPaperWidth() : null;
    }

    public void setPaperWidth(String paperWidth) {
        if (paperWidth == null) {
            if (setup.isSetPaperWidth()) {
                setup.unsetPaperWidth();
            }
        } else {
            setup.setPaperWidth(paperWidth);
        }
    }

    public Long getFirstPageNumber() {
        return setup.isSetFirstPageNumber() ? setup.getFirstPageNumber() : null;
    }

    public void setFirstPageNumber(Long firstPageNumber) {
        if (firstPageNumber == null) {
            if (setup.isSetFirstPageNumber()) {
                setup.unsetFirstPageNumber();
            }
        } else {
            setup.setFirstPageNumber(firstPageNumber);
        }
    }

    public PageSetupOrientation getOrientation() {
        return setup.isSetOrientation() ? PageSetupOrientation.valueOf(setup.getOrientation()) : null;
    }

    public void setOrientation(PageSetupOrientation orientation) {
        if (orientation == null) {
            if (setup.isSetOrientation()) {
                setup.unsetOrientation();
            }
        } else {
            setup.setOrientation(orientation.underlying);
        }
    }

    public Boolean isBlackAndWhite() {
        return setup.isSetBlackAndWhite() ? setup.getBlackAndWhite() : null;
    }

    public void setBlackAndWhite(Boolean blackAndWhite) {
        if (blackAndWhite == null) {
            if (setup.isSetBlackAndWhite()) {
                setup.unsetBlackAndWhite();
            }
        } else {
            setup.setBlackAndWhite(blackAndWhite);
        }
    }

    public Boolean isDraft() {
        return setup.isSetDraft() ? setup.getDraft() : null;
    }

    public void setDraft(Boolean draft) {
        if (draft == null) {
            if (setup.isSetDraft()) {
                setup.unsetDraft();
            }
        } else {
            setup.setDraft(draft);
        }
    }

    public Boolean isUseFirstPageNumber() {
        return setup.isSetUseFirstPageNumber() ? setup.getUseFirstPageNumber() : null;
    }

    public void setUseFirstPageNumber(Boolean useFirstPageNumber) {
        if (useFirstPageNumber == null) {
            if (setup.isSetUseFirstPageNumber()) {
                setup.unsetUseFirstPageNumber();
            }
        } else {
            setup.setUseFirstPageNumber(useFirstPageNumber);
        }
    }

    public Integer getHorizontalDpi() {
        return setup.isSetHorizontalDpi() ? setup.getHorizontalDpi() : null;
    }

    public void setHorizontalDpi(Integer horizontalDpi) {
        if (horizontalDpi == null) {
            if (setup.isSetHorizontalDpi()) {
                setup.unsetHorizontalDpi();
            }
        } else {
            setup.setHorizontalDpi(horizontalDpi);
        }
    }

    public Integer getVerticalDpi() {
        return setup.isSetVerticalDpi() ? setup.getVerticalDpi() : null;
    }

    public void setVerticalDpi(Integer verticalDpi) {
        if (verticalDpi == null) {
            if (setup.isSetVerticalDpi()) {
                setup.unsetVerticalDpi();
            }
        } else {
            setup.setVerticalDpi(verticalDpi);
        }
    }

    public Long getCopies() {
        return setup.isSetCopies() ? setup.getCopies() : null;
    }

    public void setCopies(Long copies) {
        if (copies == null) {
            if (setup.isSetCopies()) {
                setup.unsetCopies();
            }
        } else {
            setup.setCopies(copies);
        }
    }
}
