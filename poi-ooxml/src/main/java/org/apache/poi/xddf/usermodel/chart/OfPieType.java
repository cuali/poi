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

import org.openxmlformats.schemas.drawingml.x2006.chart.STOfPieType;

/**
 * Whether the secondary part of an OfPie chart is a pie or a bar.
 *
 * @since 6.1.0
 */
public enum OfPieType {
    PIE(STOfPieType.PIE),
    BAR(STOfPieType.BAR);

    final STOfPieType.Enum underlying;

    OfPieType(STOfPieType.Enum type) {
        this.underlying = type;
    }

    private static final HashMap<STOfPieType.Enum, OfPieType> reverse = new HashMap<>();
    static {
        for (OfPieType value : values()) {
            reverse.put(value.underlying, value);
        }
    }

    static OfPieType valueOf(STOfPieType.Enum type) {
        return reverse.get(type);
    }
}
