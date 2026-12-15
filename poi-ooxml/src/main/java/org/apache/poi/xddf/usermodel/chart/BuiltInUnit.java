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

import org.openxmlformats.schemas.drawingml.x2006.chart.STBuiltInUnit;

/**
 * The built-in display unit of a value axis.
 *
 * @since 6.1.0
 */
public enum BuiltInUnit {
    HUNDREDS(STBuiltInUnit.HUNDREDS),
    THOUSANDS(STBuiltInUnit.THOUSANDS),
    TEN_THOUSANDS(STBuiltInUnit.TEN_THOUSANDS),
    HUNDRED_THOUSANDS(STBuiltInUnit.HUNDRED_THOUSANDS),
    MILLIONS(STBuiltInUnit.MILLIONS),
    TEN_MILLIONS(STBuiltInUnit.TEN_MILLIONS),
    HUNDRED_MILLIONS(STBuiltInUnit.HUNDRED_MILLIONS),
    BILLIONS(STBuiltInUnit.BILLIONS),
    TRILLIONS(STBuiltInUnit.TRILLIONS);

    final STBuiltInUnit.Enum underlying;

    BuiltInUnit(STBuiltInUnit.Enum unit) {
        this.underlying = unit;
    }

    private static final HashMap<STBuiltInUnit.Enum, BuiltInUnit> reverse = new HashMap<>();
    static {
        for (BuiltInUnit value : values()) {
            reverse.put(value.underlying, value);
        }
    }

    static BuiltInUnit valueOf(STBuiltInUnit.Enum unit) {
        return reverse.get(unit);
    }
}
