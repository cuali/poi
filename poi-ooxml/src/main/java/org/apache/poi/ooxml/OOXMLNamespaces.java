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
 * Namespace URIs of the Office Open XML (OOXML) formats.
 *
 * @since 6.1.0
 */
public final class OOXMLNamespaces {

    private OOXMLNamespaces() {
    }

    /**
     * The DrawingML main namespace, used by shape, text, fill, line and effect properties.
     */
    public static final String NS_DRAWINGML = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /**
     * The DrawingML chart namespace.
     */
    public static final String NS_CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    /**
     * The PresentationML main namespace, used by slides, slide masters and slide layouts.
     */
    public static final String NS_PRESENTATIONML = "http://schemas.openxmlformats.org/presentationml/2006/main";

    /**
     * The WordprocessingML main namespace, used by Word documents.
     */
    public static final String NS_WORDPROCESSINGML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /**
     * The SpreadsheetML main namespace, used by Excel workbooks.
     */
    public static final String NS_SPREADSHEETML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /**
     * The officeDocument relationships namespace, used to reference parts
     * such as images, charts and hyperlinks.
     */
    public static final String NS_OFFICE_DOCUMENT_RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /**
     * The DrawingML table namespace.
     */
    public static final String NS_DRAWINGML_TABLE = "http://schemas.openxmlformats.org/drawingml/2006/table";

    /**
     * The DrawingML diagram namespace.
     */
    public static final String NS_DRAWINGML_DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

    /**
     * The PresentationML OLE namespace, used for embedded OLE objects.
     */
    public static final String NS_PRESENTATIONML_OLE = "http://schemas.openxmlformats.org/presentationml/2006/ole";

    /**
     * The DrawingML wordprocessingDrawing namespace, used by inline and anchor drawing references.
     */
    public static final String NS_DRAWINGML_WORDPROCESSING_DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

    /**
     * The officeDocument math namespace, used by OMML equations.
     */
    public static final String NS_OFFICE_DOCUMENT_MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    /**
     * The officeDocument docPropsVTypes namespace, used by variant property values.
     */
    public static final String NS_OFFICE_DOCUMENT_DOC_PROPS_VTYPES = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
}
