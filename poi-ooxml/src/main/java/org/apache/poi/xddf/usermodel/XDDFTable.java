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

import java.util.ArrayList;
import java.util.Collections;
import java.util.Iterator;
import java.util.List;
import java.util.function.BiConsumer;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTable;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableRow;

/**
 * A DrawingML table.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTable implements Iterable<XDDFTableRow> {
    private final CTTable table;

    @Internal
    public XDDFTable(CTTable table) {
        this.table = table;
    }

    @Internal
    public static XDDFTable of(CTTable table) {
        return table == null ? null : new XDDFTable(table);
    }

    public static XDDFTable newInstance() {
        return new XDDFTable(CTTable.Factory.newInstance());
    }

    @Internal
    public CTTable getXmlObject() {
        return table;
    }

    public XDDFTableProperties getProperties() {
        return table.isSetTblPr() ? new XDDFTableProperties(table.getTblPr()) : null;
    }

    public XDDFTableProperties getOrCreateProperties() {
        return new XDDFTableProperties(table.isSetTblPr() ? table.getTblPr() : table.addNewTblPr());
    }

    public XDDFTableGrid getGrid() {
        return table.getTblGrid() == null ? null : new XDDFTableGrid(table.getTblGrid());
    }

    public XDDFTableGrid getOrCreateGrid() {
        return new XDDFTableGrid(table.getTblGrid() == null ? table.addNewTblGrid() : table.getTblGrid());
    }

    public int getRowCount() {
        return table.sizeOfTrArray();
    }

    /**
     * @return the number of columns defined in the table grid
     * @since 6.1.0
     */
    public int getColumnCount() {
        XDDFTableGrid grid = getGrid();
        return grid == null ? 0 : grid.getColumnCount();
    }

    /**
     * @param idx the column index (0-based)
     * @return the column width in EMUs
     * @since 6.1.0
     */
    public long getColumnWidth(int idx) {
        XDDFTableGrid grid = getGrid();
        if (grid == null) {
            throw new IllegalStateException("table has no grid");
        }
        return grid.getColumnWidth(idx);
    }

    /**
     * @param idx the column index (0-based)
     * @param width the column width in EMUs
     * @since 6.1.0
     */
    public void setColumnWidth(int idx, long width) {
        getOrCreateGrid().setColumnWidth(idx, width);
    }

    @Override
    public Iterator<XDDFTableRow> iterator() {
        return getRows().iterator();
    }

    public List<XDDFTableRow> getRows() {
        final int size = table.sizeOfTrArray();
        List<XDDFTableRow> rows = new ArrayList<>(size);
        for (int i = 0; i < size; i++) {
            rows.add(new XDDFTableRow(table.getTrArray(i)));
        }
        return Collections.unmodifiableList(rows);
    }

    public XDDFTableRow getRow(int idx) {
        return new XDDFTableRow(table.getTrArray(idx));
    }

    /**
     * @param row the 0-based row index
     * @param col the 0-based column index
     * @return the cell at the given position, or null if out of bounds
     * @since 6.1.0
     */
    public XDDFTableCell getCell(int row, int col) {
        if (row < 0 || getRowCount() <= row) {
            return null;
        }
        XDDFTableRow r = getRow(row);
        if (col < 0 || r.getCellCount() <= col) {
            return null;
        }
        return r.getCell(col);
    }

    public XDDFTableRow addRow() {
        return new XDDFTableRow(table.addNewTr());
    }

    public XDDFTableRow insertRow(int idx) {
        return new XDDFTableRow(table.insertNewTr(idx));
    }

    public void removeRow(int idx) {
        table.removeTr(idx);
    }

    /**
     * Merges the cells in the given range. The first cell of the range gets the
     * row and column span, the other cells are marked as merged.
     *
     * @param firstRow the first row index (0-based, inclusive)
     * @param lastRow the last row index (0-based, inclusive)
     * @param firstCol the first column index (0-based, inclusive)
     * @param lastCol the last column index (0-based, inclusive)
     * @since 6.1.0
     */
    public void mergeCells(int firstRow, int lastRow, int firstCol, int lastCol) {
        if (firstRow > lastRow) {
            throw new IllegalArgumentException(
                "Cannot merge, first row > last row : " + firstRow + " > " + lastRow);
        }
        if (firstCol > lastCol) {
            throw new IllegalArgumentException(
                "Cannot merge, first column > last column : " + firstCol + " > " + lastCol);
        }

        final int rowSpan = lastRow - firstRow + 1;
        final boolean mergeRowRequired = rowSpan > 1;
        final int colSpan = lastCol - firstCol + 1;
        final boolean mergeColumnRequired = colSpan > 1;

        for (int rowIdx = firstRow; rowIdx <= lastRow; rowIdx++) {
            XDDFTableRow row = getRow(rowIdx);
            for (int colIdx = firstCol; colIdx <= lastCol; colIdx++) {
                XDDFTableCell cell = row.getCell(colIdx);
                if (mergeRowRequired) {
                    if (rowIdx == firstRow) {
                        cell.setRowSpan(rowSpan);
                    } else {
                        cell.setVMerge(true);
                    }
                }
                if (mergeColumnRequired) {
                    if (colIdx == firstCol) {
                        cell.setGridSpan(colSpan);
                    } else {
                        cell.setHMerge(true);
                    }
                }
            }
        }
    }

    /**
     * Resolves the part style of a table style for the given cell position,
     * applying the first/last row and column, banding, corner and right-to-left
     * rules. If the resolved part has no style, the style of the whole table is
     * returned.
     *
     * @param row the 0-based row index of the cell
     * @param col the 0-based column index of the cell
     * @param override the part to use instead of the calculated one, or null
     * @param style the table style to resolve
     * @return the part style, or null if the style is null
     * @since 6.1.0
     */
    @Internal
    public XDDFTablePartStyle getPartStyle(int row, int col, XDDFTableStyle.TablePart override, XDDFTableStyle style) {
        if (style == null) {
            return null;
        }

        final XDDFTableProperties pr = getProperties();
        final boolean firstRow = pr != null && Boolean.TRUE.equals(pr.getFirstRow());
        final boolean lastRow = pr != null && Boolean.TRUE.equals(pr.getLastRow());
        final boolean firstCol = pr != null && Boolean.TRUE.equals(pr.getFirstCol());
        final boolean lastCol = pr != null && Boolean.TRUE.equals(pr.getLastCol());
        final boolean bandRow = pr != null && Boolean.TRUE.equals(pr.getBandRow());
        final boolean bandCol = pr != null && Boolean.TRUE.equals(pr.getBandCol());
        final boolean rtl = pr != null && Boolean.TRUE.equals(pr.getRtl());

        final int rowCount = getRowCount();
        final int colCount = getGrid() == null ? 0 : getGrid().getColumnCount();
        final int firstColIdx = rtl ? colCount - 1 : 0;
        final int lastColIdx = rtl ? 0 : colCount - 1;

        XDDFTableStyle.TablePart part;
        if (override != null) {
            part = override;
        } else if (firstRow && row == 0 && firstCol && col == firstColIdx) {
            part = rtl ? XDDFTableStyle.TablePart.neCell : XDDFTableStyle.TablePart.nwCell;
        } else if (firstRow && row == 0 && lastCol && col == lastColIdx) {
            part = rtl ? XDDFTableStyle.TablePart.nwCell : XDDFTableStyle.TablePart.neCell;
        } else if (lastRow && row == rowCount - 1 && firstCol && col == firstColIdx) {
            part = rtl ? XDDFTableStyle.TablePart.seCell : XDDFTableStyle.TablePart.swCell;
        } else if (lastRow && row == rowCount - 1 && lastCol && col == lastColIdx) {
            part = rtl ? XDDFTableStyle.TablePart.swCell : XDDFTableStyle.TablePart.seCell;
        } else if (firstRow && row == 0) {
            part = XDDFTableStyle.TablePart.firstRow;
        } else if (lastRow && row == rowCount - 1) {
            part = XDDFTableStyle.TablePart.lastRow;
        } else if (firstCol && col == firstColIdx) {
            part = XDDFTableStyle.TablePart.firstCol;
        } else if (lastCol && col == lastColIdx) {
            part = XDDFTableStyle.TablePart.lastCol;
        } else {
            part = XDDFTableStyle.TablePart.wholeTbl;
            final int bandRowIdx = row + (firstRow ? 1 : 0);
            final int bandColIdx = (rtl ? colCount - 1 - col : col) + (firstCol ? 1 : 0);
            if (bandRow) {
                part = (bandRowIdx & 1) == 0 ? XDDFTableStyle.TablePart.band1H : XDDFTableStyle.TablePart.band2H;
            } else if (bandCol) {
                part = (bandColIdx & 1) == 0 ? XDDFTableStyle.TablePart.band1V : XDDFTableStyle.TablePart.band2V;
            }
        }

        XDDFTablePartStyle partStyle = style.getPartStyle(part);
        return partStyle == null ? style.getPartStyle(XDDFTableStyle.TablePart.wholeTbl) : partStyle;
    }

    /**
     * Applies the given action to the cell properties which share the given edge with
     * the merged range containing the cell at the given position. The first cell of the
     * merged range is included if it isn't the cell itself.
     *
     * @param row the 0-based row index of the cell
     * @param col the 0-based column index of the cell
     * @param edge the edge, one of left, right, top or bottom
     * @param action the action to apply to the shared cell properties
     * @since 6.1.0
     */
    @Internal
    public void forEachSharedEdge(int row, int col, XDDFTableCellProperties.Edge edge,
            BiConsumer<XDDFTableCellProperties, XDDFTableCellProperties.Edge> action) {
        if (edge == null || edge == XDDFTableCellProperties.Edge.TOP_LEFT_TO_BOTTOM_RIGHT
                || edge == XDDFTableCellProperties.Edge.BOTTOM_LEFT_TO_TOP_RIGHT) {
            throw new IllegalArgumentException("Only the four cell edges are supported: " + edge);
        }

        int firstRow = row;
        int firstCol = col;
        while (firstCol > 0 && isHMerged(firstRow, firstCol)) {
            firstCol--;
        }
        while (firstRow > 0 && isVMerged(firstRow, firstCol)) {
            firstRow--;
        }

        XDDFTableCell firstCell = getCell(firstRow, firstCol);
        if (firstCell == null) {
            return;
        }
        final int rowCount = getRowCount();
        final int colCount = getGrid() == null ? 0 : getGrid().getColumnCount();
        final int lastRow = Math.min(firstRow + firstCell.getRowSpan(), rowCount) - 1;
        final int lastCol = Math.min(firstCol + firstCell.getGridSpan(), colCount) - 1;

        // the borders of the first cell apply to the whole merged range
        final boolean outerEdge = (firstRow == row && firstCol == col) || switch (edge) {
            case TOP -> row == firstRow;
            case BOTTOM -> row == lastRow;
            case LEFT -> col == firstCol;
            case RIGHT -> col == lastCol;
            default -> false;
        };
        // the edges inside a merged range aren't visible
        if (!outerEdge) {
            return;
        }

        if (firstRow != row || firstCol != col) {
            XDDFTableCellProperties props = firstCell.getOrCreateProperties();
            action.accept(props, edge);
        }

        switch (edge) {
            case TOP -> applyToRow(firstRow - 1, firstCol, lastCol, XDDFTableCellProperties.Edge.BOTTOM, action);
            case BOTTOM -> applyToRow(lastRow + 1, firstCol, lastCol, XDDFTableCellProperties.Edge.TOP, action);
            case LEFT -> applyToColumn(firstCol - 1, firstRow, lastRow, XDDFTableCellProperties.Edge.RIGHT, action);
            case RIGHT -> applyToColumn(lastCol + 1, firstRow, lastRow, XDDFTableCellProperties.Edge.LEFT, action);
            default -> { }
        }
    }

    /**
     * Copies the line properties of the given edge of the cell to the cells which share
     * the edge.
     *
     * @param row the 0-based row index of the cell
     * @param col the 0-based column index of the cell
     * @param edge the edge
     * @since 6.1.0
     */
    @Internal
    public void syncBorder(int row, int col, XDDFTableCellProperties.Edge edge) {
        XDDFTableCell cell = getCell(row, col);
        XDDFTableCellProperties own = cell == null ? null : cell.getProperties();
        XDDFLineProperties line = own == null ? null : own.getLineProperties(edge);
        if (line == null) {
            return;
        }
        forEachSharedEdge(row, col, edge, (props, sharedEdge) -> {
            XDDFLineProperties target = props.getOrCreateLineProperties(sharedEdge);
            // copy before setting, setting the same element disconnects it
            target.getXmlObject().set(line.getXmlObject().copy());
        });
    }

    /**
     * Removes the line properties of the given edge from the cell and the cells which
     * share the edge.
     *
     * @param row the 0-based row index of the cell
     * @param col the 0-based column index of the cell
     * @param edge the edge
     * @since 6.1.0
     */
    @Internal
    public void removeBorder(int row, int col, XDDFTableCellProperties.Edge edge) {
        XDDFTableCell cell = getCell(row, col);
        XDDFTableCellProperties own = cell == null ? null : cell.getProperties();
        if (own != null) {
            own.removeLineProperties(edge);
        }
        forEachSharedEdge(row, col, edge, (props, sharedEdge) -> props.removeLineProperties(sharedEdge));
    }

    private boolean isHMerged(int row, int col) {
        XDDFTableCell cell = getCell(row, col);
        return cell != null && cell.isHMerge();
    }

    private boolean isVMerged(int row, int col) {
        XDDFTableCell cell = getCell(row, col);
        return cell != null && cell.isVMerge();
    }

    private void applyToRow(int rowIdx, int firstCol, int lastCol, XDDFTableCellProperties.Edge edge,
            BiConsumer<XDDFTableCellProperties, XDDFTableCellProperties.Edge> action) {
        for (int colIdx = firstCol; colIdx <= lastCol; colIdx++) {
            applyToCell(rowIdx, colIdx, edge, action);
        }
    }

    private void applyToColumn(int colIdx, int firstRow, int lastRow, XDDFTableCellProperties.Edge edge,
            BiConsumer<XDDFTableCellProperties, XDDFTableCellProperties.Edge> action) {
        for (int rowIdx = firstRow; rowIdx <= lastRow; rowIdx++) {
            applyToCell(rowIdx, colIdx, edge, action);
        }
    }

    private void applyToCell(int rowIdx, int colIdx, XDDFTableCellProperties.Edge edge,
            BiConsumer<XDDFTableCellProperties, XDDFTableCellProperties.Edge> action) {
        XDDFTableCell cell = getCell(rowIdx, colIdx);
        if (cell != null) {
            action.accept(cell.getOrCreateProperties(), edge);
        }
    }
}
