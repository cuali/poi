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

package org.apache.poi.ooxml;

/**
 * Namespace and relationship URIs of Microsoft Office extensions to the
 * Office Open XML formats.
 *
 * @since 6.1.0
 */
public final class MicrosoftNamespaces {

    private MicrosoftNamespaces() {
    }

    /**
     * The Microsoft Office namespace, used by Office drawing and VML content.
     */
    public static final String URN_OFFICE = "urn:schemas-microsoft-com:office:office";

    /**
     * The Microsoft Excel namespace, used by spreadsheet drawing content.
     */
    public static final String URN_EXCEL = "urn:schemas-microsoft-com:office:excel";

    /**
     * The Microsoft Word namespace, used by word processing drawing content.
     */
    public static final String URN_WORD = "urn:schemas-microsoft-com:office:word";

    /**
     * The VML (Vector Markup Language) namespace.
     */
    public static final String URN_VML = "urn:schemas-microsoft-com:vml";

    /**
     * The Word 2006 wordml namespace.
     */
    public static final String NS_WORD_2006_WORDML = "http://schemas.microsoft.com/office/word/2006/wordml";

    /**
     * The Word 2010 wordml namespace.
     */
    public static final String NS_WORD_2010_WORDML = "http://schemas.microsoft.com/office/word/2010/wordml";

    /**
     * The Word 2012 wordml namespace.
     */
    public static final String NS_WORD_2012_WORDML = "http://schemas.microsoft.com/office/word/2012/wordml";

    /**
     * The Office 2010 DrawingML extension namespace.
     */
    public static final String NS_DRAWING_2010_MAIN = "http://schemas.microsoft.com/office/drawing/2010/main";

    /**
     * The Office 2012 chart extension namespace.
     */
    public static final String NS_DRAWING_2012_CHART = "http://schemas.microsoft.com/office/drawing/2012/chart";

    /**
     * The Office 2016 SVG DrawingML extension namespace.
     */
    public static final String NS_DRAWING_2016_SVG_MAIN = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

    /**
     * The Mac DrawingML namespace.
     */
    public static final String NS_MAC_DRAWINGML_2008_MAIN = "http://schemas.microsoft.com/office/mac/drawingml/2008/main";

    /**
     * The PowerPoint 2010 namespace.
     */
    public static final String NS_POWERPOINT_2010_MAIN = "http://schemas.microsoft.com/office/powerpoint/2010/main";

    /**
     * The SpreadsheetML 2009/9 extension namespace.
     */
    public static final String NS_SPREADSHEETML_2009_9_MAIN = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    /**
     * The SpreadsheetML 2009/9 accessibility extension namespace.
     */
    public static final String NS_SPREADSHEETML_2009_9_AC = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

    /**
     * The SpreadsheetML 2015/02 extension namespace.
     */
    public static final String NS_SPREADSHEETML_2015_02_MAIN = "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main";

    /**
     * The Microsoft digital signature namespace.
     */
    public static final String NS_DIGSIG_2006 = "http://schemas.microsoft.com/office/2006/digsig";
}
