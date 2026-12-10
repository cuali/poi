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

import org.openxmlformats.schemas.drawingml.x2006.chart.STTrendlineType;

/**
 * The type of a trendline.
 *
 * @since 6.1.0
 */
public enum TrendlineType {
    EXPONENTIAL(STTrendlineType.EXP),
    LINEAR(STTrendlineType.LINEAR),
    LOGARITHMIC(STTrendlineType.LOG),
    MOVING_AVERAGE(STTrendlineType.MOVING_AVG),
    POLYNOMIAL(STTrendlineType.POLY),
    POWER(STTrendlineType.POWER);

    final STTrendlineType.Enum underlying;

    TrendlineType(STTrendlineType.Enum type) {
        this.underlying = type;
    }

    private static final HashMap<STTrendlineType.Enum, TrendlineType> reverse = new HashMap<>();
    static {
        for (TrendlineType value : values()) {
            reverse.put(value.underlying, value);
        }
    }

    static TrendlineType valueOf(STTrendlineType.Enum type) {
        return reverse.get(type);
    }
}
