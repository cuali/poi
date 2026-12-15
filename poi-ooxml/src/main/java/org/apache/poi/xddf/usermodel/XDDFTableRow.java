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

import org.apache.poi.ooxml.util.POIXMLUnits;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableRow;

/**
 * A row of a DrawingML table.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFTableRow implements Iterable<XDDFTableCell> {
    private final CTTableRow row;

    @Internal
    public XDDFTableRow(CTTableRow row) {
        this.row = row;
    }

    @Internal
    public static XDDFTableRow of(CTTableRow row) {
        return row == null ? null : new XDDFTableRow(row);
    }

    @Internal
    public CTTableRow getXmlObject() {
        return row;
    }

    /**
     * @return the row height in EMUs, or 0 if unset
     */
    public long getHeight() {
        return row.xgetH() == null ? 0L : POIXMLUnits.parseLength(row.xgetH());
    }

    /**
     * @param height the row height in EMUs
     */
    public void setHeight(long height) {
        row.setH(height);
    }

    public int getCellCount() {
        return row.sizeOfTcArray();
    }

    @Override
    public Iterator<XDDFTableCell> iterator() {
        return getCells().iterator();
    }

    public List<XDDFTableCell> getCells() {
        final int size = row.sizeOfTcArray();
        List<XDDFTableCell> cells = new ArrayList<>(size);
        for (int i = 0; i < size; i++) {
            cells.add(new XDDFTableCell(row.getTcArray(i)));
        }
        return Collections.unmodifiableList(cells);
    }

    public XDDFTableCell getCell(int idx) {
        return new XDDFTableCell(row.getTcArray(idx));
    }

    public XDDFTableCell addCell() {
        return new XDDFTableCell(row.addNewTc());
    }

    public XDDFTableCell insertCell(int idx) {
        return new XDDFTableCell(row.insertNewTc(idx));
    }

    public void removeCell(int idx) {
        row.removeTc(idx);
    }

    /**
     * Merges the cells in the given range. The first cell gets the column span,
     * the other cells are marked as merged.
     *
     * @param firstCol the first column index (0-based, inclusive)
     * @param lastCol the last column index (0-based, inclusive)
     * @since 6.1.0
     */
    public void mergeCells(int firstCol, int lastCol) {
        if (firstCol >= lastCol) {
            throw new IllegalArgumentException(
                "Cannot merge, first column >= last column : " + firstCol + " >= " + lastCol);
        }
        final int colSpan = lastCol - firstCol + 1;
        getCell(firstCol).setGridSpan(colSpan);
        for (int colIdx = firstCol + 1; colIdx <= lastCol; colIdx++) {
            getCell(colIdx).setHMerge(true);
        }
    }

    /**
     * @since 6.1.0
     */
    public XDDFExtensionList getExtensionList() {
        return XDDFExtensionListSupport.get(row.isSetExtLst(), row::getExtLst);
    }

    /**
     * @since 6.1.0
     */
    public XDDFExtensionList getOrCreateExtensionList() {
        return XDDFExtensionListSupport.getOrCreate(row.isSetExtLst(), row::getExtLst, row::addNewExtLst);
    }

    /**
     * @since 6.1.0
     */
    public void setExtensionList(XDDFExtensionList list) {
        XDDFExtensionListSupport.set(list, row.isSetExtLst(), row::getExtLst, row::addNewExtLst,
            row::unsetExtLst);
    }

    /**
     * @since 6.1.0
     */
    public void removeExtensionList() {
        XDDFExtensionListSupport.remove(row.isSetExtLst(), row::unsetExtLst);
    }
}
