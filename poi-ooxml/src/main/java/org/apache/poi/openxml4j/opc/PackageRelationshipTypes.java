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

package org.apache.poi.openxml4j.opc;

/**
 * Relationship types.
 */
public interface PackageRelationshipTypes {
    /**
     * Core properties relationship type.
     *
     *  <p>
     *  The standard specifies a source relations ship for the Core File Properties part as follows:
     *  <code>http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties.</code>
     *  </p>
     *  <p>
     *   Office uses the following source relationship for the Core File Properties part:
     *   <code>http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties.</code>
     * </p>
     * See 2.1.33 Part 1 Section 15.2.11.1, Core File Properties Part in [MS-OE376].pdf
     */
    String CORE_PROPERTIES = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    /**
     * Core properties relationship type as defined in ECMA 376.
     * <p>
     * See 2.1.33 Part 1 Section 15.2.11.1, Core File Properties Part in [MS-OE376].pdf.
     * The case of 'officedocument' matches what appears in the pdf.
     * </p>
     */
    String CORE_PROPERTIES_ECMA376 = "http://schemas.openxmlformats.org/officedocument/2006/relationships/metadata/core-properties";

    /**
     * Namespace of Core properties relationship type as defined in ECMA 376
     */
    String CORE_PROPERTIES_ECMA376_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /**
     * Digital signature relationship type.
     */
    String DIGITAL_SIGNATURE = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";

    /**
     * Digital signature certificate relationship type.
     */
    String DIGITAL_SIGNATURE_CERTIFICATE = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/certificate";

    /**
     * Digital signature origin relationship type.
     */
    String DIGITAL_SIGNATURE_ORIGIN = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";

    /**
     * Thumbnail relationship type.
     */
    String THUMBNAIL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail";

    /**
     * Extended properties relationship type.
     */
    String EXTENDED_PROPERTIES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";

    /**
     * Extended properties relationship type for strict ooxml.
     */
    String STRICT_EXTENDED_PROPERTIES = "http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties";

    /**
     * Custom properties relationship type.
     */
    String CUSTOM_PROPERTIES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";

    /**
     * Core document relationship type.
     */
    String CORE_DOCUMENT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

    /**
     * Core document relationship type for strict ooxml.
     */
    String STRICT_CORE_DOCUMENT = "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument";

    /**
     * Custom XML relationship type.
     */
    String CUSTOM_XML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";

    /**
     * OLE object relationship type.
     */
    String OLE_OBJECT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";

    /**
     * Embedded package relationship type.
     */
    String PACKAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";

    /**
     * Video relationship type.
     */
    String VIDEO = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video";

    /**
     * Attached template relationship type.
     */
    String ATTACHED_TEMPLATE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate";

    /**
     * Notes slide relationship type.
     */
    String NOTES_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";

    /**
     * Slide relationship type.
     */
    String SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";

    /**
     * Slide layout relationship type.
     */
    String SLIDE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";

    /**
     * Slide master relationship type.
     */
    String SLIDE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";

    /**
     * Notes master relationship type.
     */
    String NOTES_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster";

    /**
     * Comments relationship type.
     */
    String COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";

    /**
     * Comment authors relationship type.
     */
    String COMMENT_AUTHORS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors";

    /**
     * Theme relationship type.
     */
    String THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

    /**
     * VML drawing relationship type.
     */
    String VML_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";

    /**
     * Chart relationship type.
     */
    String CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";

    /**
     * Table styles relationship type.
     */
    String TABLE_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles";

    /**
     * Font relationship type.
     */
    String FONT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font";

    /**
     * Workbook relationship type.
     */
    String WORKBOOK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/workbook";

    /**
     * Worksheet relationship type.
     */
    String WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";

    /**
     * Chartsheet relationship type.
     */
    String CHARTSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet";

    /**
     * Shared strings relationship type.
     */
    String SHARED_STRINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";

    /**
     * Drawing relationship type.
     */
    String DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";

    /**
     * XML maps relationship type.
     */
    String XML_MAPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/xmlMaps";

    /**
     * Table single cells relationship type.
     */
    String TABLE_SINGLE_CELLS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableSingleCells";

    /**
     * Table relationship type.
     */
    String TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";

    /**
     * ActiveX control relationship type.
     */
    String CONTROL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/control";

    /**
     * Dialog sheet relationship type.
     */
    String DIALOGSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet";

    /**
     * Calculation chain relationship type.
     */
    String CALC_CHAIN = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain";

    /**
     * External link relationship type.
     */
    String EXTERNAL_LINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink";

    /**
     * Printer settings relationship type.
     */
    String PRINTER_SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings";

    /**
     * Pivot table relationship type.
     */
    String PIVOT_TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable";

    /**
     * Pivot cache definition relationship type.
     */
    String PIVOT_CACHE_DEFINITION = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition";

    /**
     * Pivot cache records relationship type.
     */
    String PIVOT_CACHE_RECORDS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords";

    /**
     * Control properties relationship type.
     */
    String CTRL_PROP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp";

    /**
     * Custom property relationship type.
     */
    String CUSTOM_PROPERTY = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customProperty";

    /**
     * Revision headers relationship type.
     */
    String REVISION_HEADERS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/revisionHeaders";

    /**
     * Diagram data relationship type.
     */
    String DIAGRAM_DATA = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData";

    /**
     * Diagram layout relationship type.
     */
    String DIAGRAM_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout";

    /**
     * Diagram quick style relationship type.
     */
    String DIAGRAM_QUICK_STYLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle";

    /**
     * Diagram colors relationship type.
     */
    String DIAGRAM_COLORS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors";

    /**
     * Glossary document relationship type.
     */
    String GLOSSARY_DOCUMENT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument";

    /**
     * Numbering relationship type.
     */
    String NUMBERING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";

    /**
     * Font table relationship type.
     */
    String FONT_TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable";

    /**
     * Settings relationship type.
     */
    String SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";

    /**
     * Web settings relationship type.
     */
    String WEB_SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings";

    /**
     * Header relationship type.
     */
    String HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";

    /**
     * Footer relationship type.
     */
    String FOOTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";

    /**
     * Footnotes relationship type.
     */
    String FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";

    /**
     * Endnotes relationship type.
     */
    String ENDNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";

    /**
     * Image type.
     */
    String IMAGE_PART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

    /**
     * hdphoto type.
     */
    String HDPHOTO_PART = "http://schemas.microsoft.com/office/2007/relationships/hdphoto";

    /**
     * ActiveX control binary type.
     */
    String ACTIVEX_CONTROL_BINARY = "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary";

    /**
     * Extended chart type.
     */
    String CHART_EX = "http://schemas.microsoft.com/office/2014/relationships/chartEx";

    /**
     * Diagram drawing type.
     */
    String DIAGRAM_DRAWING = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

    /**
     * Embedded media type.
     */
    String MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media";

    /**
     * VBA project type.
     */
    String VBA_PROJECT = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

    /**
     * Macro sheet type.
     */
    String XL_MACROSHEET = "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet";

    /**
     * International macro sheet type.
     */
    String XL_INTL_MACROSHEET = "http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet";

    /**
     * Hyperlink type.
     */
    String HYPERLINK_PART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

    /**
     * Style type.
     */
    String STYLE_PART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";

    /**
     * External Link to another Document
     */
    String EXTERNAL_LINK_PATH = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";

    /**
     * Visio 2010 VSDX equivalent of package {@link #CORE_DOCUMENT}
     */
    String VISIO_CORE_DOCUMENT = "http://schemas.microsoft.com/visio/2010/relationships/document";

    /**
     * Visio 2010 masters part.
     */
    String VISIO_MASTERS = "http://schemas.microsoft.com/visio/2010/relationships/masters";

    /**
     * Visio 2010 master part.
     */
    String VISIO_MASTER = "http://schemas.microsoft.com/visio/2010/relationships/master";

    /**
     * Visio 2010 pages part.
     */
    String VISIO_PAGES = "http://schemas.microsoft.com/visio/2010/relationships/pages";

    /**
     * Visio 2010 page part.
     */
    String VISIO_PAGE = "http://schemas.microsoft.com/visio/2010/relationships/page";

    /**
     * Visio 2010 windows part.
     */
    String VISIO_WINDOWS = "http://schemas.microsoft.com/visio/2010/relationships/windows";
}
