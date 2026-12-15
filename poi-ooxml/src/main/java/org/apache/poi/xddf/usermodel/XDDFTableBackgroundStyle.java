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

package org.apache.poi.xddf.usermodel;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableBackgroundStyle;

/**
 * The background style of a table style, i.e. the fill and effect applied to
 * the whole table.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTableBackgroundStyle {
    private final CTTableBackgroundStyle background;

    @Internal
    public XDDFTableBackgroundStyle(CTTableBackgroundStyle background) {
        this.background = background;
    }

    @Internal
    public static XDDFTableBackgroundStyle of(CTTableBackgroundStyle background) {
        return background == null ? null : new XDDFTableBackgroundStyle(background);
    }

    @Internal
    public CTTableBackgroundStyle getXmlObject() {
        return background;
    }

    /**
     * @return the fill, or null if none is set
     */
    public XDDFFillProperties getFillProperties() {
        return background.isSetFill() ? XDDFFillChoice.get(background.getFill()) : null;
    }

    /**
     * @param properties the fill, or null to unset
     */
    public void setFillProperties(XDDFFillProperties properties) {
        if (properties == null) {
            if (background.isSetFill()) {
                background.unsetFill();
            }
        } else {
            unsetFillReference();
            XDDFFillChoice.set(background.isSetFill() ? background.getFill() : background.addNewFill(), properties);
        }
    }

    public XDDFStyleMatrixReference getFillReference() {
        return background.isSetFillRef() ? new XDDFStyleMatrixReference(background.getFillRef()) : null;
    }

    public XDDFStyleMatrixReference getOrCreateFillReference() {
        if (!background.isSetFillRef()) {
            unsetFill();
            background.addNewFillRef();
        }
        return new XDDFStyleMatrixReference(background.getFillRef());
    }

    public void setFillReference(XDDFStyleMatrixReference reference) {
        if (reference == null) {
            unsetFillReference();
        } else {
            unsetFill();
            background.setFillRef(reference.getXmlObject());
        }
    }

    private void unsetFill() {
        if (background.isSetFill()) {
            background.unsetFill();
        }
    }

    private void unsetFillReference() {
        if (background.isSetFillRef()) {
            background.unsetFillRef();
        }
    }

    /**
     * @return the effect properties, or null if none are set
     */
    public XDDFEffectProperties getEffectProperties() {
        return XDDFEffectProperties.of(background.getEffect());
    }

    /**
     * @return the effect properties, creating them if necessary
     */
    public XDDFEffectProperties getOrCreateEffectProperties() {
        if (!background.isSetEffect()) {
            unsetEffectReference();
            background.addNewEffect();
        }
        return XDDFEffectProperties.of(background.getEffect());
    }

    public XDDFStyleMatrixReference getEffectReference() {
        return background.isSetEffectRef() ? new XDDFStyleMatrixReference(background.getEffectRef()) : null;
    }

    public XDDFStyleMatrixReference getOrCreateEffectReference() {
        if (!background.isSetEffectRef()) {
            unsetEffect();
            background.addNewEffectRef();
        }
        return new XDDFStyleMatrixReference(background.getEffectRef());
    }

    public void setEffectReference(XDDFStyleMatrixReference reference) {
        if (reference == null) {
            unsetEffectReference();
        } else {
            unsetEffect();
            background.setEffectRef(reference.getXmlObject());
        }
    }

    private void unsetEffect() {
        if (background.isSetEffect()) {
            background.unsetEffect();
        }
    }

    private void unsetEffectReference() {
        if (background.isSetEffectRef()) {
            background.unsetEffectRef();
        }
    }
}
