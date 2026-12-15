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

import java.util.HashMap;

import org.openxmlformats.schemas.drawingml.x2006.chart.STSplitType;

/**
 * How the slices of an OfPie chart are split between the two pies/bars.
 *
 * @since 6.1.0
 */
public enum SplitType {
    AUTO(STSplitType.AUTO),
    CUSTOM(STSplitType.CUST),
    PERCENT(STSplitType.PERCENT),
    POSITION(STSplitType.POS),
    VALUE(STSplitType.VAL);

    final STSplitType.Enum underlying;

    SplitType(STSplitType.Enum type) {
        this.underlying = type;
    }

    private static final HashMap<STSplitType.Enum, SplitType> reverse = new HashMap<>();
    static {
        for (SplitType value : values()) {
            reverse.put(value.underlying, value);
        }
    }

    static SplitType valueOf(STSplitType.Enum type) {
        return reverse.get(type);
    }
}
