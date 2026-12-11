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

import java.util.function.Supplier;

import org.apache.poi.util.Internal;
import org.openxmlformats.schemas.drawingml.x2006.main.CTOfficeArtExtensionList;

/**
 * Shared implementation of the extension list accessors of the XDDF wrappers
 * around DrawingML types.
 *
 * @since 6.1.0
 */
@Internal
final class XDDFExtensionListSupport {
    private XDDFExtensionListSupport() {
    }

    static XDDFExtensionList get(boolean isSet, Supplier<CTOfficeArtExtensionList> getter) {
        return isSet ? new XDDFExtensionList(getter.get()) : null;
    }

    static XDDFExtensionList getOrCreate(boolean isSet, Supplier<CTOfficeArtExtensionList> getter,
            Supplier<CTOfficeArtExtensionList> creator) {
        return new XDDFExtensionList(isSet ? getter.get() : creator.get());
    }

    static void set(XDDFExtensionList list, boolean isSet, Supplier<CTOfficeArtExtensionList> getter,
            Supplier<CTOfficeArtExtensionList> creator, Runnable unsetter) {
        if (list == null) {
            if (isSet) {
                unsetter.run();
            }
            return;
        }
        CTOfficeArtExtensionList target = isSet ? getter.get() : creator.get();
        // setting the currently attached element would disconnect it
        if (target != list.getXmlObject()) {
            target.set(list.getXmlObject());
        }
    }

    static void remove(boolean isSet, Runnable unsetter) {
        if (isSet) {
            unsetter.run();
        }
    }
}
