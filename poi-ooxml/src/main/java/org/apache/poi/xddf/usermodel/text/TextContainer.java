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

package org.apache.poi.xddf.usermodel.text;

import java.util.Optional;
import java.util.function.Function;
import java.util.function.Predicate;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextCharacterProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraphProperties;

/**
 * A container of text properties, which can resolve properties that aren't
 * defined on the text body itself.
 * <p>
 * The property search is a chain: a text run asks its paragraph, the paragraph
 * asks its text body, and the text body asks its container. Each element checks
 * its own properties first and only delegates to its container if the property
 * isn't defined there. The {@code isSet} predicate distinguishes a property
 * that is defined (and therefore stops the search, even if the resulting value
 * is null) from a property that isn't defined.
 * <p>
 * The implementation of this interface in a document format (e.g. XSLF) is the
 * place where format specific fallbacks - like placeholder styles, themes or
 * master text styles - are applied.
 */
@Beta
@Internal
public interface TextContainer {

    /**
     * @param isSet tests if the property is defined in the given properties
     * @param getter reads the property from the given properties
     * @param level the 1-based paragraph level, used to look up level specific styles
     * @return the property value, or empty if it isn't defined in this container
     */
    <R> Optional<R> findDefinedParagraphProperty(Predicate<CTTextParagraphProperties> isSet,
        Function<CTTextParagraphProperties, R> getter, int level);

    /**
     * @param isSet tests if the property is defined in the given properties
     * @param getter reads the property from the given properties
     * @param level the 1-based paragraph level, used to look up level specific styles
     * @return the property value, or empty if it isn't defined in this container
     */
    <R> Optional<R> findDefinedRunProperty(Predicate<CTTextCharacterProperties> isSet,
        Function<CTTextCharacterProperties, R> getter, int level);

}
