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

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertFalse;
import static org.junit.jupiter.api.Assertions.assertInstanceOf;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertNull;
import static org.junit.jupiter.api.Assertions.assertSame;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import java.util.Arrays;

import org.apache.poi.xddf.usermodel.text.AnchorType;
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import org.apache.poi.xddf.usermodel.text.TextHorizontalOverflow;
import org.apache.poi.xddf.usermodel.text.TextVerticalType;
import org.apache.xmlbeans.XmlObject;
import org.junit.jupiter.api.Test;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTable;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableCell;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableCellProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTablePartStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyle;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableStyleCellStyle;

class TestXDDFTableModel {

    @Test
    void testTableProperties() {
        XDDFTable table = XDDFTable.newInstance();
        assertNull(table.getProperties());
        assertNull(table.getGrid());

        XDDFTableProperties props = table.getOrCreateProperties();
        assertSame(props.getXmlObject(), table.getProperties().getXmlObject());

        assertNull(props.getTableStyleId());
        assertNull(props.getFirstRow());
        assertNull(props.getBandCol());
        assertNull(props.getRtl());

        props.setTableStyleId("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}");
        assertEquals("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", props.getTableStyleId());
        props.setTableStyleId(null);
        assertNull(props.getTableStyleId());

        props.setFirstRow(true);
        props.setBandCol(false);
        props.setRtl(true);
        assertEquals(Boolean.TRUE, props.getFirstRow());
        assertEquals(Boolean.FALSE, props.getBandCol());
        assertEquals(Boolean.TRUE, props.getRtl());

        props.setFirstRow(null);
        props.setBandCol(null);
        props.setRtl(null);
        assertNull(props.getFirstRow());
        assertNull(props.getBandCol());
        assertNull(props.getRtl());
    }

    @Test
    void testTableGrid() {
        XDDFTable table = XDDFTable.newInstance();
        XDDFTableGrid grid = table.getOrCreateGrid();
        assertSame(grid.getXmlObject(), table.getGrid().getXmlObject());
        assertEquals(0, grid.getColumnCount());

        grid.addColumn(1000);
        grid.addColumn(2000);
        assertEquals(2, grid.getColumnCount());
        assertEquals(1000, grid.getColumnWidth(0));
        assertEquals(2000, grid.getColumnWidth(1));

        grid.setColumnWidth(0, 500);
        assertEquals(500, grid.getColumnWidth(0));

        grid.insertColumn(1, 750);
        assertEquals(3, grid.getColumnCount());
        assertEquals(750, grid.getColumnWidth(1));
        assertEquals(2000, grid.getColumnWidth(2));

        grid.removeColumn(0);
        assertEquals(2, grid.getColumnCount());
        assertEquals(750, grid.getColumnWidth(0));
    }

    @Test
    void testTableColumnExtensionList() {
        XDDFTableGrid grid = XDDFTable.newInstance().getOrCreateGrid();
        grid.addColumn(1000);
        grid.addColumn(2000);

        assertNull(grid.getExtensionList(0));
        assertNull(grid.getExtensionList(1));

        XDDFExtensionList list = grid.getOrCreateExtensionList(0);
        assertNotNull(list);
        assertSame(list.getXmlObject(), grid.getExtensionList(0).getXmlObject());
        assertNull(grid.getExtensionList(1));

        grid.setExtensionList(1, list);
        assertNotNull(grid.getExtensionList(1));

        grid.setExtensionList(0, null);
        assertNull(grid.getExtensionList(0));

        grid.removeExtensionList(1);
        assertNull(grid.getExtensionList(1));
    }

    @Test
    void testTableRowsAndCells() {
        XDDFTable table = XDDFTable.newInstance();
        table.getOrCreateGrid();
        assertEquals(0, table.getRowCount());
        assertTrue(table.getRows().isEmpty());

        XDDFTableRow row = table.addRow();
        assertEquals(1, table.getRowCount());
        assertSame(row.getXmlObject(), table.getRow(0).getXmlObject());

        row.setHeight(254000);
        assertEquals(254000, row.getHeight());

        XDDFTableRow inserted = table.insertRow(0);
        inserted.setHeight(127000);
        assertEquals(2, table.getRowCount());
        assertEquals(127000, table.getRow(0).getHeight());
        assertEquals(254000, table.getRow(1).getHeight());

        table.removeRow(0);
        assertEquals(1, table.getRowCount());
        assertEquals(254000, table.getRow(0).getHeight());

        assertEquals(0, row.getCellCount());
        XDDFTableCell cell = row.addCell();
        assertEquals(1, row.getCellCount());
        assertSame(cell.getXmlObject(), row.getCell(0).getXmlObject());

        XDDFTableCell insertedCell = row.insertCell(0);
        assertEquals(2, row.getCellCount());
        assertSame(insertedCell.getXmlObject(), row.getCell(0).getXmlObject());

        row.removeCell(0);
        assertEquals(1, row.getCellCount());
        assertSame(cell.getXmlObject(), row.getCell(0).getXmlObject());
        assertEquals(1, row.getCells().size());
    }

    @Test
    void testTableCell() {
        XDDFTableCell cell = XDDFTableCell.newInstance();
        assertNull(cell.getProperties());
        assertNull(cell.getTextBody());
        assertNull(cell.getId());

        assertEquals(1, cell.getRowSpan());
        assertEquals(1, cell.getGridSpan());
        assertFalse(cell.isHMerge());
        assertFalse(cell.isVMerge());

        cell.setRowSpan(2);
        cell.setGridSpan(3);
        cell.setHMerge(true);
        cell.setVMerge(true);
        cell.setId("cell-1");

        assertEquals(2, cell.getRowSpan());
        assertEquals(3, cell.getGridSpan());
        assertTrue(cell.isHMerge());
        assertTrue(cell.isVMerge());
        assertEquals("cell-1", cell.getId());

        cell.setHMerge(false);
        cell.setVMerge(false);
        assertFalse(cell.isHMerge());
        assertFalse(cell.isVMerge());

        cell.unsetRowSpan();
        cell.unsetGridSpan();
        assertEquals(1, cell.getRowSpan());
        assertEquals(1, cell.getGridSpan());

        XDDFTableCellProperties props = cell.getOrCreateProperties();
        assertSame(props.getXmlObject(), cell.getProperties().getXmlObject());

        XDDFTextBody body = cell.getOrCreateTextBody();
        body.addNewParagraph().appendRegularRun("x");
        assertSame(body.getXmlObject(), cell.getTextBody().getXmlObject());
        cell.setTextBody(null);
        assertNull(cell.getTextBody());
    }

    @Test
    void testTableCellProperties() {
        XDDFTableCell cell = XDDFTableCell.newInstance();
        XDDFTableCellProperties props = cell.getOrCreateProperties();

        assertNull(props.getLeftMargin());
        assertNull(props.getAnchor());
        assertNull(props.getTextDirection());
        assertNull(props.getFillProperties());
        assertNull(props.getLeftLineProperties());

        props.setLeftMargin(12700);
        props.setRightMargin(25400);
        props.setTopMargin(38100);
        props.setBottomMargin(50800);
        assertEquals(12700L, props.getLeftMargin().longValue());
        assertEquals(25400L, props.getRightMargin().longValue());
        assertEquals(38100L, props.getTopMargin().longValue());
        assertEquals(50800L, props.getBottomMargin().longValue());

        props.unsetLeftMargin();
        assertNull(props.getLeftMargin());

        props.setAnchor(AnchorType.CENTER);
        assertEquals(AnchorType.CENTER, props.getAnchor());
        props.setAnchor(null);
        assertNull(props.getAnchor());

        props.setTextDirection(TextVerticalType.VERTICAL);
        assertEquals(TextVerticalType.VERTICAL, props.getTextDirection());
        props.setTextDirection(null);
        assertNull(props.getTextDirection());

        props.setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(PresetColor.RED)));
        assertInstanceOf(XDDFSolidFillProperties.class, props.getFillProperties());
        props.setFillProperties(null);
        assertNull(props.getFillProperties());

        XDDFLineProperties left = props.getOrCreateLeftLineProperties();
        left.setWidth(1.5);
        assertEquals(1.5, props.getLeftLineProperties().getWidth().doubleValue());
        assertNotNull(props.getOrCreateTopLineProperties());
        assertNotNull(props.getOrCreateRightLineProperties());
        assertNotNull(props.getOrCreateBottomLineProperties());

        props.unsetLeftLineProperties();
        assertNull(props.getLeftLineProperties());
    }

    @Test
    void testTableStyle() {
        CTTableStyle ctStyle = CTTableStyle.Factory.newInstance();
        XDDFTableStyle style = new XDDFTableStyle(ctStyle);

        assertNull(style.getStyleId());
        assertNull(style.getStyleName());
        assertNull(style.getPartStyle(XDDFTableStyle.TablePart.wholeTbl));

        style.setStyleId("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}");
        style.setStyleName("my style");
        assertEquals("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", style.getStyleId());
        assertEquals("my style", style.getStyleName());

        ctStyle.addNewWholeTbl();
        ctStyle.addNewBand1H();
        assertSame(ctStyle.getWholeTbl(), style.getPartStyle(XDDFTableStyle.TablePart.wholeTbl).getXmlObject());
        assertSame(ctStyle.getBand1H(), style.getPartStyle(XDDFTableStyle.TablePart.band1H).getXmlObject());
        assertNull(style.getPartStyle(XDDFTableStyle.TablePart.firstRow));
    }

    @Test
    void testTablePartStyle() {
        XDDFTablePartStyle part = new XDDFTablePartStyle(CTTablePartStyle.Factory.newInstance());

        assertNull(part.getTextStyle());
        assertNull(part.getCellStyle());

        XDDFTableStyleTextStyle textStyle = part.getOrCreateTextStyle();
        textStyle.setBold(OnOffStyleType.ON);
        assertEquals(OnOffStyleType.ON, part.getTextStyle().getBold());

        XDDFTableStyleCellStyle cellStyle = part.getOrCreateCellStyle();
        assertEquals(cellStyle.getXmlObject(), part.getCellStyle().getXmlObject());
    }

    @Test
    void testTableStyleCellStyle() {
        XDDFTableStyleCellStyle style = new XDDFTableStyleCellStyle(CTTableStyleCellStyle.Factory.newInstance());

        assertFalse(style.isSetFill());
        assertFalse(style.isSetFillReference());
        assertNull(style.getFillProperties());
        assertNull(style.getFillReference());

        style.setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(PresetColor.BLUE)));
        assertTrue(style.isSetFill());
        assertInstanceOf(XDDFSolidFillProperties.class, style.getFillProperties());
        style.setFillProperties(null);
        assertFalse(style.isSetFill());

        XDDFStyleMatrixReference reference = style.getOrCreateFillReference();
        reference.setIndex(3);
        reference.setColor(XDDFColor.from(PresetColor.GREEN));
        assertEquals(3, style.getFillReference().getIndex());
        assertNotNull(style.getFillReference().getColor());

        style.setFillReference(null);
        assertFalse(style.isSetFillReference());
        assertNull(style.getFillReference());
    }

    @Test
    void testTableCellWrapping() {
        CTTableCell bean = CTTableCell.Factory.newInstance();
        XDDFTableCell cell = XDDFTableCell.of(bean);
        assertSame(bean, cell.getXmlObject());
        assertSame(bean, XDDFTableCell.of((XmlObject) bean).getXmlObject());
        assertNull(XDDFTableCell.of(CTTable.Factory.newInstance()));
        assertNull(XDDFTableCell.of((CTTableCell) null));

        XDDFTableCellProperties props = new XDDFTableCellProperties(CTTableCellProperties.Factory.newInstance());
        assertEquals(props.getXmlObject(), XDDFTableCellProperties.of(props.getXmlObject()).getXmlObject());
        assertNull(XDDFTableCellProperties.of(null));
    }
    @Test
    void testTableStyleChoiceExclusivity() {
        XDDFTableProperties props = new XDDFTableProperties(CTTableProperties.Factory.newInstance());
        props.setTableStyleId("{id}");
        props.getOrCreateTableStyle();
        assertNull(props.getTableStyleId());

        props.setTableStyleId("{id2}");
        assertNull(props.getTableStyle());
    }

    @Test
    void testTablePartStyleAuthoring() {
        XDDFTableStyle style = XDDFTableStyle.newInstance();
        assertNull(style.getPartStyle(XDDFTableStyle.TablePart.firstRow));

        assertNotNull(style.getOrCreatePartStyle(XDDFTableStyle.TablePart.firstRow));
        style.getOrCreatePartStyle(XDDFTableStyle.TablePart.band1H);
        assertTrue(style.getXmlObject().isSetFirstRow());
        assertTrue(style.getXmlObject().isSetBand1H());

        style.unsetPartStyle(XDDFTableStyle.TablePart.firstRow);
        assertNull(style.getPartStyle(XDDFTableStyle.TablePart.firstRow));
    }

    @Test
    void testNewRowHeightIsZero() {
        XDDFTable table = XDDFTable.newInstance();
        table.getOrCreateGrid().addColumn(1000);
        XDDFTableRow row = table.addRow();
        // the required h attribute is not set for a new row, reading must not throw
        assertEquals(0, row.getHeight());
    }

    @Test
    void testCellPropertiesDiagonalsHeadersAndOverflow() {
        XDDFTableCellProperties props = new XDDFTableCellProperties(CTTableCellProperties.Factory.newInstance());

        props.getOrCreateTopLeftToBottomRightLineProperties().setWidth(2.0);
        assertEquals(2.0, props.getTopLeftToBottomRightLineProperties().getWidth(), 0);
        props.getOrCreateBottomLeftToTopRightLineProperties().setWidth(1.5);
        assertEquals(1.5, props.getBottomLeftToTopRightLineProperties().getWidth(), 0);
        props.unsetBottomLeftToTopRightLineProperties();
        assertNull(props.getBottomLeftToTopRightLineProperties());

        props.setAnchorCentered(true);
        assertEquals(Boolean.TRUE, props.isAnchorCentered());
        props.setAnchorCentered(null);
        assertNull(props.isAnchorCentered());

        props.setHorizontalOverflow(TextHorizontalOverflow.OVERFLOW);
        assertEquals(TextHorizontalOverflow.OVERFLOW, props.getHorizontalOverflow());
        props.setHorizontalOverflow(null);
        assertNull(props.getHorizontalOverflow());

        props.setHeaders(Arrays.asList("a", "b"));
        assertEquals(Arrays.asList("a", "b"), props.getHeaders());
        props.setHeaders(null);
        assertTrue(props.getHeaders().isEmpty());
    }

    @Test
    void testBackgroundAndCellStyleHolders() {
        XDDFTableStyle style = XDDFTableStyle.newInstance();
        assertNull(style.getBackgroundStyle());

        XDDFTableBackgroundStyle bg = style.getOrCreateBackgroundStyle();
        bg.setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(PresetColor.RED)));
        assertInstanceOf(XDDFSolidFillProperties.class, style.getBackgroundStyle().getFillProperties());
        bg.getOrCreateEffectReference().setIndex(2L);
        assertEquals(2L, bg.getEffectReference().getIndex());

        XDDFTableStyleCellStyle cellStyle = new XDDFTableStyleCellStyle(CTTableStyleCellStyle.Factory.newInstance());
        XDDFTableCellBorderStyle borders = cellStyle.getOrCreateCellBorders();
        borders.getOrCreateEdge(XDDFTableCellBorderStyle.Edge.insideH)
            .getOrCreateLineProperties().setWidth(1.0);
        assertEquals(1.0, cellStyle.getCellBorders()
            .getEdge(XDDFTableCellBorderStyle.Edge.insideH)
            .getLineProperties().getWidth(), 0);

        XDDFCell3D cell3D = cellStyle.getOrCreateCell3D();
        cell3D.setPresetMaterial(PresetMaterialType.METAL);
        assertEquals(PresetMaterialType.METAL, cellStyle.getCell3D().getPresetMaterial());
        cell3D.getOrCreateBevel().setPreset(BevelPresetType.CIRCLE);
        assertEquals(BevelPresetType.CIRCLE, cellStyle.getCell3D().getBevel().getPreset());
    }
    @Test
    void testCellBorderEdges() {
        XDDFTableCellProperties props = new XDDFTableCellProperties(CTTableCellProperties.Factory.newInstance());
        assertNull(props.getLineProperties(XDDFTableCellProperties.Edge.TOP));

        props.getOrCreateLineProperties(XDDFTableCellProperties.Edge.TOP).setWidth(1.5);
        assertEquals(1.5, props.getLineProperties(XDDFTableCellProperties.Edge.TOP).getWidth(), 0);

        props.removeLineProperties(XDDFTableCellProperties.Edge.TOP);
        assertNull(props.getLineProperties(XDDFTableCellProperties.Edge.TOP));
    }

    @Test
    void testLineDefaults() {
        XDDFLineProperties line = new XDDFLineProperties();
        line.setFillProperties(new XDDFNoFillProperties());
        line.setDefaults();

        assertEquals(PresetLineDash.SOLID, line.getPresetDash().getValue());
        assertEquals(CompoundLine.SINGLE, line.getCompoundLine());
        assertEquals(PenAlignment.CENTER, line.getPenAlignment());
        assertEquals(LineCap.FLAT, line.getLineCap());
        assertNotNull(line.getHeadEnd());
        assertEquals(LineEndType.NONE, line.getHeadEnd().getType());
        assertNotNull(line.getTailEnd());
        assertEquals(LineEndType.NONE, line.getTailEnd().getType());
    }

    @Test
    void testPartStyleSelection() {
        XDDFTable table = XDDFTable.newInstance();
        XDDFTableGrid grid = table.getOrCreateGrid();
        grid.addColumn(1000);
        grid.addColumn(1000);
        table.addRow().addCell();
        table.addRow().addCell();

        XDDFTableStyle style = XDDFTableStyle.newInstance();
        style.getOrCreatePartStyle(XDDFTableStyle.TablePart.firstRow)
            .getOrCreateCellStyle()
            .setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(PresetColor.RED)));
        style.getOrCreatePartStyle(XDDFTableStyle.TablePart.nwCell)
            .getOrCreateCellStyle()
            .setFillProperties(new XDDFSolidFillProperties(XDDFColor.from(PresetColor.BLUE)));

        XDDFTableProperties props = table.getOrCreateProperties();
        props.setFirstRow(true);
        props.setFirstCol(true);

        // the corner cell takes precedence over the first row
        XDDFTablePartStyle part = table.getPartStyle(0, 0, null, style);
        assertEquals(PresetColor.BLUE,
            ((XDDFColorPreset) ((XDDFSolidFillProperties) part.getCellStyle().getFillProperties()).getColor()).getValue());

        // a non-corner cell of the first row
        part = table.getPartStyle(0, 1, null, style);
        assertEquals(PresetColor.RED,
            ((XDDFColorPreset) ((XDDFSolidFillProperties) part.getCellStyle().getFillProperties()).getColor()).getValue());

        // an explicit override
        part = table.getPartStyle(1, 1, XDDFTableStyle.TablePart.firstRow, style);
        assertEquals(PresetColor.RED,
            ((XDDFColorPreset) ((XDDFSolidFillProperties) part.getCellStyle().getFillProperties()).getColor()).getValue());
    }

    @Test
    void testSharedEdgeBorders() {
        XDDFTable table = XDDFTable.newInstance();
        table.getOrCreateGrid().addColumn(1000);
        table.getOrCreateGrid().addColumn(1000);
        table.addRow().addCell();
        table.addRow().addCell();
        table.getRow(0).addCell();
        table.getRow(1).addCell();

        XDDFTableCell topLeft = table.getCell(0, 0);
        topLeft.getOrCreateProperties()
            .getOrCreateLineProperties(XDDFTableCellProperties.Edge.RIGHT)
            .setWidth(1.0);

        table.syncBorder(0, 0, XDDFTableCellProperties.Edge.RIGHT);
        assertEquals(1.0, table.getCell(0, 1).getProperties()
            .getLineProperties(XDDFTableCellProperties.Edge.LEFT).getWidth(), 0);

        table.removeBorder(0, 0, XDDFTableCellProperties.Edge.RIGHT);
        assertNull(table.getCell(0, 0).getProperties()
            .getLineProperties(XDDFTableCellProperties.Edge.RIGHT));
        assertNull(table.getCell(0, 1).getProperties()
            .getLineProperties(XDDFTableCellProperties.Edge.LEFT));
    }

    @Test
    void testSharedEdgeBordersOfMergedCells() {
        XDDFTable table = XDDFTable.newInstance();
        table.getOrCreateGrid().addColumn(1000);
        table.getOrCreateGrid().addColumn(1000);
        table.addRow().addCell();
        table.addRow().addCell();
        table.getRow(0).addCell();
        table.getRow(1).addCell();

        table.getCell(0, 0).setGridSpan(2);
        table.getCell(0, 1).setHMerge(true);
        table.getCell(0, 0).getOrCreateProperties()
            .getOrCreateLineProperties(XDDFTableCellProperties.Edge.BOTTOM)
            .setWidth(2.0);

        table.syncBorder(0, 0, XDDFTableCellProperties.Edge.BOTTOM);
        assertEquals(2.0, table.getCell(1, 0).getProperties()
            .getLineProperties(XDDFTableCellProperties.Edge.TOP).getWidth(), 0);
        assertEquals(2.0, table.getCell(1, 1).getProperties()
            .getLineProperties(XDDFTableCellProperties.Edge.TOP).getWidth(), 0);
    }

    @Test
    void testTableIterationColumnsAndMerge() {
        XDDFTable table = XDDFTable.newInstance();
        assertEquals(0, table.getColumnCount());
        table.getOrCreateGrid().addColumn(1000);
        table.getOrCreateGrid().addColumn(2000);
        assertEquals(2, table.getColumnCount());
        assertEquals(1000, table.getColumnWidth(0));
        table.setColumnWidth(1, 500);
        assertEquals(500, table.getColumnWidth(1));

        table.addRow().addCell();
        table.addRow().addCell();
        table.getRow(0).addCell();
        table.getRow(1).addCell();

        int rows = 0;
        for (XDDFTableRow row : table) {
            int cells = 0;
            for (XDDFTableCell cell : row) {
                assertNotNull(cell);
                cells++;
            }
            assertEquals(2, cells);
            rows++;
        }
        assertEquals(2, rows);

        table.mergeCells(0, 1, 0, 1);
        XDDFTableCell first = table.getCell(0, 0);
        assertEquals(2, first.getRowSpan());
        assertEquals(2, first.getGridSpan());
        assertTrue(table.getCell(0, 1).isHMerge());
        assertTrue(table.getCell(1, 0).isVMerge());
        assertTrue(table.getCell(1, 1).isHMerge());
        assertTrue(table.getCell(1, 1).isVMerge());

        assertThrows(IllegalArgumentException.class, () -> table.mergeCells(1, 0, 0, 1));
        assertThrows(IllegalArgumentException.class, () -> table.mergeCells(0, 1, 1, 0));
    }

    @Test
    void testTableRowMergeAndExtensionList() {
        XDDFTableRow row = XDDFTable.newInstance().addRow();
        row.addCell();
        row.addCell();
        row.mergeCells(0, 1);
        assertEquals(2, row.getCell(0).getGridSpan());
        assertTrue(row.getCell(1).isHMerge());
        assertThrows(IllegalArgumentException.class, () -> row.mergeCells(0, 0));

        assertNull(row.getExtensionList());
        assertNotNull(row.getOrCreateExtensionList());
        assertNotNull(row.getExtensionList());
        row.removeExtensionList();
        assertNull(row.getExtensionList());
    }

    @Test
    void testTablePropertiesEffectsAndExtensionList() {
        XDDFTableProperties props = XDDFTable.newInstance().getOrCreateProperties();

        assertNull(props.getEffectList());
        assertNotNull(props.getOrCreateEffectList());
        assertNotNull(props.getEffectList());
        props.removeEffectList();
        assertNull(props.getEffectList());

        assertNull(props.getEffectContainer());
        assertNotNull(props.getOrCreateEffectContainer());
        assertNotNull(props.getEffectContainer());
        props.removeEffectContainer();
        assertNull(props.getEffectContainer());

        assertNull(props.getExtensionList());
        assertNotNull(props.getOrCreateExtensionList());
        assertNotNull(props.getExtensionList());
        props.removeExtensionList();
        assertNull(props.getExtensionList());
    }

    @Test
    void testTableStyleExtensionList() {
        XDDFTableStyle style = new XDDFTableStyle(CTTableStyle.Factory.newInstance());
        assertNull(style.getExtensionList());
        assertNotNull(style.getOrCreateExtensionList());
        assertNotNull(style.getExtensionList());
        style.removeExtensionList();
        assertNull(style.getExtensionList());
    }
}
