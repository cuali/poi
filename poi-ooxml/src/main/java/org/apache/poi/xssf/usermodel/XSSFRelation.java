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
package org.apache.poi.xssf.usermodel;

import java.util.HashMap;
import java.util.Map;

import org.apache.poi.ooxml.OOXMLNamespaces;
import org.apache.poi.ooxml.POIXMLDocument;
import org.apache.poi.ooxml.POIXMLRelation;
import org.apache.poi.openxml4j.opc.PackageRelationshipTypes;
import org.apache.poi.util.Removal;
import org.apache.poi.xssf.model.CalculationChain;
import org.apache.poi.xssf.model.CommentsTable;
import org.apache.poi.xssf.model.ExternalLinksTable;
import org.apache.poi.xssf.model.MapInfo;
import org.apache.poi.xssf.model.SharedStringsTable;
import org.apache.poi.xssf.model.SingleXmlCells;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.model.ThemesTable;

/**
 * Defines namespaces, content types and normal file names / naming
 *  patterns, for the well-known XSSF format parts.
 */
public final class XSSFRelation extends POIXMLRelation {

    /**
     * A map to lookup POIXMLRelation by its relation type
     */
    private static final Map<String, XSSFRelation> _table = new HashMap<>();


    public static final XSSFRelation WORKBOOK = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
        PackageRelationshipTypes.WORKBOOK,
        "/xl/workbook.xml"
    );

    public static final XSSFRelation MACROS_WORKBOOK = new XSSFRelation(
        "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
        PackageRelationshipTypes.CORE_DOCUMENT,
        "/xl/workbook.xml"
    );

    public static final XSSFRelation TEMPLATE_WORKBOOK = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
        PackageRelationshipTypes.CORE_DOCUMENT,
        "/xl/workbook.xml"
    );

    public static final XSSFRelation MACRO_TEMPLATE_WORKBOOK = new XSSFRelation(
        "application/vnd.ms-excel.template.macroEnabled.main+xml",
        PackageRelationshipTypes.CORE_DOCUMENT,
        "/xl/workbook.xml"
    );

    public static final XSSFRelation MACRO_ADDIN_WORKBOOK = new XSSFRelation(
        "application/vnd.ms-excel.addin.macroEnabled.main+xml",
        PackageRelationshipTypes.CORE_DOCUMENT,
        "/xl/workbook.xml"
    );

    public static final XSSFRelation XLSB_BINARY_WORKBOOK = new XSSFRelation(
        "application/vnd.ms-excel.sheet.binary.macroEnabled.main",
        PackageRelationshipTypes.CORE_DOCUMENT,
        "/xl/workbook.bin"
    );

    public static final XSSFRelation WORKSHEET = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        PackageRelationshipTypes.WORKSHEET,
        "/xl/worksheets/sheet#.xml",
        XSSFSheet::new, XSSFSheet::new
    );

    public static final XSSFRelation CHARTSHEET = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml",
        PackageRelationshipTypes.CHARTSHEET,
        "/xl/chartsheets/sheet#.xml",
        null, XSSFChartSheet::new
    );

    public static final XSSFRelation CHART_EX = new XSSFRelation(
        "application/vnd.ms-office.chartex+xml",
        PackageRelationshipTypes.CHART_EX,
        "/xl/charts/chartEx#.xml");

    public static final XSSFRelation SHARED_STRINGS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
        PackageRelationshipTypes.SHARED_STRINGS,
        "/xl/sharedStrings.xml",
        SharedStringsTable::new, SharedStringsTable::new
    );

    public static final XSSFRelation STYLES = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
        PackageRelationshipTypes.STYLE_PART,
        "/xl/styles.xml",
        StylesTable::new, StylesTable::new
    );

    public static final XSSFRelation DRAWINGS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.drawing+xml",
        PackageRelationshipTypes.DRAWING,
        "/xl/drawings/drawing#.xml",
        XSSFDrawing::new, XSSFDrawing::new
    );

    public static final XSSFRelation VML_DRAWINGS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.vmlDrawing",
        PackageRelationshipTypes.VML_DRAWING,
        "/xl/drawings/vmlDrawing#.vml",
        XSSFVMLDrawing::new, XSSFVMLDrawing::new
    );

    public static final XSSFRelation CHART = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        PackageRelationshipTypes.CHART,
        "/xl/charts/chart#.xml",
        XSSFChart::new, XSSFChart::new
    );

    public static final XSSFRelation CUSTOM_XML_MAPPINGS = new XSSFRelation(
        "application/xml",
        PackageRelationshipTypes.XML_MAPS,
        "/xl/xmlMaps.xml",
        MapInfo::new, MapInfo::new
    );

    public static final XSSFRelation SINGLE_XML_CELLS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml",
        PackageRelationshipTypes.TABLE_SINGLE_CELLS,
        "/xl/tables/tableSingleCells#.xml",
        SingleXmlCells::new, SingleXmlCells::new
    );

    public static final XSSFRelation TABLE = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
        PackageRelationshipTypes.TABLE,
        "/xl/tables/table#.xml",
        XSSFTable::new, XSSFTable::new
    );

    public static final XSSFRelation IMAGES = new XSSFRelation(
            null,
            PackageRelationshipTypes.IMAGE_PART,
            null,
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_EMF = new XSSFRelation(
            "image/x-emf",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.emf",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_WMF = new XSSFRelation(
            "image/x-wmf",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.wmf",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_PICT = new XSSFRelation(
            "image/x-pict", // TODO replace all these hardcodes by references to opc.ContentTypes
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.pict",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_JPEG = new XSSFRelation(
            "image/jpeg",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.jpeg",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_PNG = new XSSFRelation(
            "image/png",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.png",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_DIB = new XSSFRelation(
            "image/dib",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.dib",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_GIF = new XSSFRelation(
            "image/gif",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.gif",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_TIFF = new XSSFRelation(
            "image/tiff",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.tiff",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_EPS = new XSSFRelation(
            "image/x-eps",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.eps",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_BMP = new XSSFRelation(
            "image/x-ms-bmp",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.bmp",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation IMAGE_WPG = new XSSFRelation(
            "image/x-wpg",
            PackageRelationshipTypes.IMAGE_PART,
            "/xl/media/image#.wpg",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation HDPHOTO_WDP = new XSSFRelation(
            "image/vnd.ms-photo",
            PackageRelationshipTypes.HDPHOTO_PART,
            "/xl/media/hdphoto#.wdp",
            XSSFPictureData::new, XSSFPictureData::new
    );

    public static final XSSFRelation SHEET_COMMENTS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
        PackageRelationshipTypes.COMMENTS,
        "/xl/comments#.xml",
        CommentsTable::new, CommentsTable::new
    );

    public static final XSSFRelation SHEET_HYPERLINKS = new XSSFRelation(
        null,
        PackageRelationshipTypes.HYPERLINK_PART,
        null
    );

    public static final XSSFRelation OLEEMBEDDINGS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.oleObject",
        POIXMLDocument.OLE_OBJECT_REL_TYPE,
        "/xl/embeddings/oleObject#.bin"
    );

    public static final XSSFRelation PACKEMBEDDINGS = new XSSFRelation(
        null,
        POIXMLDocument.PACK_OBJECT_REL_TYPE,
        null
    );

    public static final XSSFRelation VBA_MACROS = new XSSFRelation(
        "application/vnd.ms-office.vbaProject",
        PackageRelationshipTypes.VBA_PROJECT,
        "/xl/vbaProject.bin",
        XSSFVBAPart::new, XSSFVBAPart::new
    );

    public static final XSSFRelation ACTIVEX_CONTROLS = new XSSFRelation(
        "application/vnd.ms-office.activeX+xml",
        PackageRelationshipTypes.CONTROL,
        "/xl/activeX/activeX#.xml"
    );

    public static final XSSFRelation ACTIVEX_BINS = new XSSFRelation(
        "application/vnd.ms-office.activeX",
        PackageRelationshipTypes.ACTIVEX_CONTROL_BINARY,
        "/xl/activeX/activeX#.bin"
    );

    public static final XSSFRelation MACRO_SHEET_BIN = new XSSFRelation(
        "application/vnd.ms-excel.macrosheet",
        PackageRelationshipTypes.XL_MACROSHEET,
        "/xl/macroSheets/sheet#.bin"
    );

    public static final XSSFRelation MACRO_SHEET_XML = new XSSFRelation(
            "application/vnd.ms-excel.macrosheet+xml",
            PackageRelationshipTypes.XL_MACROSHEET,
            "/xl/macroSheets/sheet#.xml"
    );

    public static final XSSFRelation INTL_MACRO_SHEET_BIN = new XSSFRelation(
        "application/vnd.ms-excel.intlmacrosheet",
        PackageRelationshipTypes.XL_INTL_MACROSHEET,
        "/xl/macroSheets/sheet#.bin"
    );

    public static final XSSFRelation INTL_MACRO_SHEET_XML = new XSSFRelation(
            "application/vnd.ms-excel.intlmacrosheet+xml",
            PackageRelationshipTypes.XL_INTL_MACROSHEET,
            "/xl/macroSheets/sheet#.xml"
    );

    public static final XSSFRelation DIALOG_SHEET_BIN = new XSSFRelation(
        null,//TODO: figure out what this should be?
        PackageRelationshipTypes.DIALOGSHEET,
        "/xl/dialogSheets/sheet#.bin"
    );

    public static final XSSFRelation THEME = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.theme+xml",
        PackageRelationshipTypes.THEME,
        "/xl/theme/theme#.xml",
        ThemesTable::new, ThemesTable::new
    );

    public static final XSSFRelation CALC_CHAIN = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
        PackageRelationshipTypes.CALC_CHAIN,
        "/xl/calcChain.xml",
        CalculationChain::new, CalculationChain::new
    );

    public static final XSSFRelation EXTERNAL_LINKS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml",
        PackageRelationshipTypes.EXTERNAL_LINK,
        "/xl/externalLinks/externalLink#.xml",
        ExternalLinksTable::new, ExternalLinksTable::new
    );

    public static final XSSFRelation PRINTER_SETTINGS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings",
        PackageRelationshipTypes.PRINTER_SETTINGS,
        "/xl/printerSettings/printerSettings#.bin"
   );
    public static final XSSFRelation PIVOT_TABLE = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml",
        PackageRelationshipTypes.PIVOT_TABLE,
        "/xl/pivotTables/pivotTable#.xml",
        XSSFPivotTable::new, XSSFPivotTable::new
    );
    public static final XSSFRelation PIVOT_CACHE_DEFINITION = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml",
        PackageRelationshipTypes.PIVOT_CACHE_DEFINITION,
        "/xl/pivotCache/pivotCacheDefinition#.xml",
        XSSFPivotCacheDefinition::new, XSSFPivotCacheDefinition::new
    );
    public static final XSSFRelation PIVOT_CACHE_RECORDS = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml",
        PackageRelationshipTypes.PIVOT_CACHE_RECORDS,
        "/xl/pivotCache/pivotCacheRecords#.xml",
        XSSFPivotCacheRecords::new, XSSFPivotCacheRecords::new
    );

    public static final XSSFRelation CTRL_PROP_RECORDS = new XSSFRelation(
        null,
        PackageRelationshipTypes.CTRL_PROP,
        "/xl/ctrlProps/ctrlProp#.xml"
    );

    public static final XSSFRelation CUSTOM_PROPERTIES = new XSSFRelation(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.customProperty",
        PackageRelationshipTypes.CUSTOM_PROPERTY,
        "/xl/customProperty#.bin"
    );

    /**
     * @deprecated use {@link OOXMLNamespaces#NS_PRESENTATIONML}
     */
    @Deprecated
    @Removal(version = "8.0.0")
    public static final String NS_PRESENTATIONML = OOXMLNamespaces.NS_PRESENTATIONML;

    /**
     * @deprecated use {@link OOXMLNamespaces#NS_WORDPROCESSINGML}
     */
    @Deprecated
    @Removal(version = "8.0.0")
    public static final String NS_WORDPROCESSINGML = OOXMLNamespaces.NS_WORDPROCESSINGML;

    /**
     * @deprecated use {@link OOXMLNamespaces#NS_SPREADSHEETML}
     */
    @Deprecated
    @Removal(version = "8.0.0")
    public static final String NS_SPREADSHEETML = OOXMLNamespaces.NS_SPREADSHEETML;

    /**
     * @deprecated use {@link OOXMLNamespaces#NS_DRAWINGML}
     */
    @Deprecated
    @Removal(version = "8.0.0")
    public static final String NS_DRAWINGML = OOXMLNamespaces.NS_DRAWINGML;

    /**
     * @deprecated use {@link OOXMLNamespaces#NS_CHART}
     */
    @Deprecated
    @Removal(version = "8.0.0")
    public static final String NS_CHART = OOXMLNamespaces.NS_CHART;

    private static final String TRANSITIONAL_RELATIONSHIPS_NS =
            PackageRelationshipTypes.CORE_PROPERTIES_ECMA376_NS + "/";
    private static final String STRICT_RELATIONSHIPS_NS =
            "http://purl.oclc.org/ooxml/officeDocument/relationships/";

    private XSSFRelation(String type, String rel, String defaultName) {
        this(type,rel, defaultName, null, null);
    }

    private XSSFRelation(String type, String rel, String defaultName,
                         NoArgConstructor noArgConstructor,
                         PackagePartConstructor packagePartConstructor) {
        super(type, rel, defaultName, noArgConstructor, packagePartConstructor, null);
        _table.put(rel, this);
    }

    /**
     * Returns the relationship type used for this relation in Strict OOXML files.
     * Strict OOXML (ISO/IEC 29500 Strict) uses the same local names as the transitional
     * {@code officeDocument} relationship types, under a different namespace.
     *
     * @return the Strict OOXML relationship type, or null if this relation is not an
     *     {@code officeDocument} relationship (for example, Microsoft extensions)
     * @since 6.0.0
     */
    public String getStrictRelation() {
        String rel = getRelation();
        if (rel != null && rel.startsWith(TRANSITIONAL_RELATIONSHIPS_NS)) {
            return STRICT_RELATIONSHIPS_NS + rel.substring(TRANSITIONAL_RELATIONSHIPS_NS.length());
        }
        return null;
    }

    /**
     * Get POIXMLRelation by relation type
     *
     * @param rel relation type, for example,
     *    <code>http://schemas.openxmlformats.org/officeDocument/2006/relationships/image</code>
     * @return registered POIXMLRelation or null if not found
     */
    public static XSSFRelation getInstance(String rel) {
        return _table.get(rel);
    }
}
