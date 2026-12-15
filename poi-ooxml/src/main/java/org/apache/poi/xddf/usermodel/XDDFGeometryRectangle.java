/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */

package org.apache.poi.xddf.usermodel;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTGeomRect;

@Beta
public class XDDFGeometryRectangle {
    private CTGeomRect rectangle;

    @Internal
    protected XDDFGeometryRectangle(CTGeomRect rectangle) {
        this.rectangle = rectangle;
    }

    @Internal
    public CTGeomRect getXmlObject() {
        return rectangle;
    }

    public String getLeft() {
        return rectangle.xgetL() == null ? null : rectangle.xgetL().getStringValue();
    }

    public void setLeft(String left) {
        rectangle.setL(left);
    }

    public String getTop() {
        return rectangle.xgetT() == null ? null : rectangle.xgetT().getStringValue();
    }

    public void setTop(String top) {
        rectangle.setT(top);
    }

    public String getRight() {
        return rectangle.xgetR() == null ? null : rectangle.xgetR().getStringValue();
    }

    public void setRight(String right) {
        rectangle.setR(right);
    }

    public String getBottom() {
        return rectangle.xgetB() == null ? null : rectangle.xgetB().getStringValue();
    }

    public void setBottom(String bottom) {
        rectangle.setB(bottom);
    }
}
