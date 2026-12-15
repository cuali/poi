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
import org.openxmlformats.schemas.drawingml.x2006.chart.CTPrintSettings;

/**
 * The print settings of a chart.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFPrintSettings {
    private final CTPrintSettings settings;

    @Internal
    public XDDFPrintSettings(CTPrintSettings settings) {
        this.settings = settings;
    }

    @Internal
    public static XDDFPrintSettings of(CTPrintSettings settings) {
        return settings == null ? null : new XDDFPrintSettings(settings);
    }

    @Internal
    public CTPrintSettings getXmlObject() {
        return settings;
    }

    /**
     * @return the header/footer settings, or null if unset
     */
    public XDDFHeaderFooter getHeaderFooter() {
        return XDDFHeaderFooter.of(settings.getHeaderFooter());
    }

    /**
     * @return the header/footer settings, creating them if necessary
     */
    public XDDFHeaderFooter getOrCreateHeaderFooter() {
        return XDDFHeaderFooter.of(settings.isSetHeaderFooter()
            ? settings.getHeaderFooter()
            : settings.addNewHeaderFooter());
    }

    /**
     * @return the page margins, or null if unset
     */
    public XDDFPageMargins getPageMargins() {
        return XDDFPageMargins.of(settings.getPageMargins());
    }

    /**
     * @return the page margins, creating them if necessary
     */
    public XDDFPageMargins getOrCreatePageMargins() {
        return XDDFPageMargins.of(settings.isSetPageMargins()
            ? settings.getPageMargins()
            : settings.addNewPageMargins());
    }

    /**
     * @return the page setup, or null if unset
     */
    public XDDFPageSetup getPageSetup() {
        return XDDFPageSetup.of(settings.getPageSetup());
    }

    /**
     * @return the page setup, creating it if necessary
     */
    public XDDFPageSetup getOrCreatePageSetup() {
        return XDDFPageSetup.of(settings.isSetPageSetup()
            ? settings.getPageSetup()
            : settings.addNewPageSetup());
    }
}
