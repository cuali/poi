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
import org.openxmlformats.schemas.drawingml.x2006.main.CTAdjPoint2D;
import org.openxmlformats.schemas.drawingml.x2006.main.CTConnectionSite;

@Beta
public class XDDFConnectionSite {
    private CTConnectionSite site;

    @Internal
    protected XDDFConnectionSite(CTConnectionSite site) {
        this.site = site;
    }

    @Internal
    public CTConnectionSite getXmlObject() {
        return site;
    }

    /**
     * @return the position of the connection site, or null if unset
     * @since 6.1.0
     */
    public XDDFAdjustPoint2D getPosition() {
        CTAdjPoint2D pos = site.getPos();
        return pos == null ? null : new XDDFAdjustPoint2D(pos);
    }

    /**
     * @return the position of the connection site, creating it if necessary
     * @since 6.1.0
     */
    public XDDFAdjustPoint2D getOrCreatePosition() {
        return new XDDFAdjustPoint2D(site.getPos() == null ? site.addNewPos() : site.getPos());
    }

    /**
     * @return the angle of the connection site, or null if unset
     * @since 6.1.0
     */
    public String getAngle() {
        return site.xgetAng() == null ? null : site.xgetAng().getStringValue();
    }

    /**
     * @param angle the angle of the connection site, a null value is ignored
     * @since 6.1.0
     */
    public void setAngle(String angle) {
        if (angle != null) {
            site.setAng(angle);
        }
    }
}
