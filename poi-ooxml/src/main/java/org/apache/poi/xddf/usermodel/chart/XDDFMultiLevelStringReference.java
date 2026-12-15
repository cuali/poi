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

import java.util.ArrayList;
import java.util.List;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTLvl;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTMultiLvlStrData;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTMultiLvlStrRef;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTStrVal;

/**
 * A multi-level category reference, as used by hierarchical category axes.
 * <p>
 * The levels are stored in the order of the underlying XML, i.e. the first
 * level is the innermost one, closest to the data points, and the last level
 * is the outermost one.
 * </p>
 *
 * @since 6.1.0
 */
@Beta
public class XDDFMultiLevelStringReference {
    private final CTMultiLvlStrRef reference;

    @Internal
    public XDDFMultiLevelStringReference(CTMultiLvlStrRef reference) {
        this.reference = reference;
    }

    @Internal
    public static XDDFMultiLevelStringReference of(CTMultiLvlStrRef reference) {
        return reference == null ? null : new XDDFMultiLevelStringReference(reference);
    }

    @Internal
    public CTMultiLvlStrRef getXmlObject() {
        return reference;
    }

    public String getFormula() {
        return reference.getF();
    }

    public void setFormula(String formula) {
        reference.setF(formula);
    }

    /**
     * @return the number of levels
     */
    public int getLevelCount() {
        return reference.isSetMultiLvlStrCache() ? reference.getMultiLvlStrCache().sizeOfLvlArray() : 0;
    }

    /**
     * @return the levels, starting with the innermost level
     */
    public List<List<String>> getLevels() {
        List<List<String>> levels = new ArrayList<>(getLevelCount());
        for (int i = 0; i < getLevelCount(); i++) {
            levels.add(getLevel(i));
        }
        return levels;
    }

    /**
     * @param index the level index, 0 is the innermost level
     * @return the values of the level, never null
     */
    public List<String> getLevel(int index) {
        List<String> values = new ArrayList<>();
        if (reference.isSetMultiLvlStrCache()) {
            CTLvl level = reference.getMultiLvlStrCache().getLvlArray(index);
            for (CTStrVal point : level.getPtArray()) {
                values.add(point.getV());
            }
        }
        return values;
    }

    /**
     * @param index the level index, 0 is the innermost level
     * @param values the values of the level
     */
    public void setLevel(int index, List<String> values) {
        CTLvl level = getOrCreateCache().getLvlArray(index);
        for (int i = level.sizeOfPtArray() - 1; i >= 0; i--) {
            level.removePt(i);
        }
        for (int i = 0; i < values.size(); i++) {
            CTStrVal point = level.addNewPt();
            point.setIdx(i);
            point.setV(values.get(i));
        }
        updatePointCount();
    }

    /**
     * Appends a level after the existing ones, i.e. as the new outermost level.
     *
     * @param values the values of the level
     */
    public void addLevel(List<String> values) {
        CTMultiLvlStrData cache = getOrCreateCache();
        CTLvl level = cache.addNewLvl();
        for (int i = 0; i < values.size(); i++) {
            CTStrVal point = level.addNewPt();
            point.setIdx(i);
            point.setV(values.get(i));
        }
        updatePointCount();
    }

    /**
     * @param index the level index, 0 is the innermost level
     */
    public void removeLevel(int index) {
        if (reference.isSetMultiLvlStrCache()) {
            reference.getMultiLvlStrCache().removeLvl(index);
            updatePointCount();
        }
    }

    /**
     * Replaces all levels.
     *
     * @param levels the levels, starting with the innermost level
     */
    public void setLevels(List<List<String>> levels) {
        CTMultiLvlStrData cache = getOrCreateCache();
        for (int i = cache.sizeOfLvlArray() - 1; i >= 0; i--) {
            cache.removeLvl(i);
        }
        for (List<String> values : levels) {
            CTLvl level = cache.addNewLvl();
            for (int i = 0; i < values.size(); i++) {
                CTStrVal point = level.addNewPt();
                point.setIdx(i);
                point.setV(values.get(i));
            }
        }
        updatePointCount();
    }

    private CTMultiLvlStrData getOrCreateCache() {
        return reference.isSetMultiLvlStrCache()
            ? reference.getMultiLvlStrCache()
            : reference.addNewMultiLvlStrCache();
    }

    private void updatePointCount() {
        int max = 0;
        CTMultiLvlStrData cache = getOrCreateCache();
        for (CTLvl level : cache.getLvlArray()) {
            max = Math.max(max, level.sizeOfPtArray());
        }
        (cache.isSetPtCount() ? cache.getPtCount() : cache.addNewPtCount()).setVal(max);
    }
}
