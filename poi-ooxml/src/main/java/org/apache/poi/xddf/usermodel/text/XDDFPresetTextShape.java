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

package org.apache.poi.xddf.usermodel.text;

import java.util.Arrays;
import java.util.Collections;
import java.util.List;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.xddf.usermodel.XDDFGeometryGuide;
import org.openxmlformats.schemas.drawingml.x2006.main.CTPresetTextShape;

/**
 * A preset text warp, as defined by the {@code prstTxWarp} element of the
 * text body properties.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFPresetTextShape {
    private final CTPresetTextShape shape;

    public XDDFPresetTextShape(TextShapeType type) {
        this(CTPresetTextShape.Factory.newInstance());
        setTextShape(type);
    }

    @Internal
    public XDDFPresetTextShape(CTPresetTextShape shape) {
        this.shape = shape;
    }

    @Internal
    public static XDDFPresetTextShape of(CTPresetTextShape shape) {
        return shape == null ? null : new XDDFPresetTextShape(shape);
    }

    @Internal
    public CTPresetTextShape getXmlObject() {
        return shape;
    }

    public TextShapeType getTextShape() {
        return TextShapeType.valueOf(shape.getPrst());
    }

    public void setTextShape(TextShapeType type) {
        if (type == null) {
            throw new IllegalArgumentException("type must not be null");
        }
        shape.setPrst(type.underlying);
    }

    public XDDFGeometryGuide addAdjustValue() {
        if (!shape.isSetAvLst()) {
            shape.addNewAvLst();
        }
        return new XDDFGeometryGuide(shape.getAvLst().addNewGd());
    }

    public XDDFGeometryGuide insertAdjustValue(int index) {
        if (!shape.isSetAvLst()) {
            shape.addNewAvLst();
        }
        return new XDDFGeometryGuide(shape.getAvLst().insertNewGd(index));
    }

    public void removeAdjustValue(int index) {
        if (shape.isSetAvLst()) {
            shape.getAvLst().removeGd(index);
        }
    }

    public XDDFGeometryGuide getAdjustValue(int index) {
        return shape.isSetAvLst() ? new XDDFGeometryGuide(shape.getAvLst().getGdArray(index)) : null;
    }

    public List<XDDFGeometryGuide> getAdjustValues() {
        if (!shape.isSetAvLst()) {
            return Collections.emptyList();
        }
        return Collections.unmodifiableList(Arrays.stream(shape.getAvLst().getGdArray())
            .map(XDDFGeometryGuide::new)
            .toList());
    }
}
