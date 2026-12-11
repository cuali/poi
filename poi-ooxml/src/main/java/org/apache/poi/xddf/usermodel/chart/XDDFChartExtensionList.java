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

import java.util.Arrays;
import java.util.Collections;
import java.util.List;
import java.util.Optional;
import java.util.function.Supplier;

import javax.xml.namespace.QName;

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlCursor;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTExtension;
import org.openxmlformats.schemas.drawingml.x2006.chart.CTExtensionList;

@Beta
public class XDDFChartExtensionList {
    private CTExtensionList list;

    public XDDFChartExtensionList() {
        this(CTExtensionList.Factory.newInstance());
    }

    @Internal
    protected XDDFChartExtensionList(CTExtensionList list) {
        this.list = list;
    }

    @Internal
    public CTExtensionList getXmlObject() {
        return list;
    }

    static XDDFChartExtensionList get(boolean isSet, Supplier<CTExtensionList> getter) {
        return isSet ? new XDDFChartExtensionList(getter.get()) : null;
    }

    static XDDFChartExtensionList getOrCreate(boolean isSet, Supplier<CTExtensionList> getter,
            Supplier<CTExtensionList> creator) {
        return new XDDFChartExtensionList(isSet ? getter.get() : creator.get());
    }

    static void set(XDDFChartExtensionList extensionList, boolean isSet, Supplier<CTExtensionList> getter,
            Supplier<CTExtensionList> creator, Runnable unsetter) {
        if (extensionList == null) {
            if (isSet) {
                unsetter.run();
            }
            return;
        }
        CTExtensionList target = isSet ? getter.get() : creator.get();
        // setting the currently attached element would disconnect it
        if (target != extensionList.getXmlObject()) {
            target.set(extensionList.getXmlObject());
        }
    }

    static void remove(boolean isSet, Runnable unsetter) {
        if (isSet) {
            unsetter.run();
        }
    }

    /**
     * @return the extensions of this list
     * @since 6.1.0
     */
    public List<CTExtension> getExtensions() {
        return Collections.unmodifiableList(Arrays.asList(list.getExtArray()));
    }

    /**
     * Adds an extension with the given uri and no content.
     *
     * @param uri the extension uri
     * @return the new extension
     * @since 6.1.0
     */
    public CTExtension addExtension(String uri) {
        CTExtension ext = list.addNewExt();
        ext.setUri(uri);
        return ext;
    }

    /**
     * Adds an extension with the given uri and content.
     *
     * @param uri the extension uri
     * @param content the content element to insert, which must be attached to a document
     * @return the new extension
     * @since 6.1.0
     */
    public CTExtension addExtension(String uri, XmlObject content) {
        CTExtension ext = addExtension(uri);
        if (content != null) {
            try (XmlCursor src = content.newCursor(); XmlCursor dst = ext.newCursor()) {
                dst.toEndToken();
                src.copyXml(dst);
            }
        }
        return ext;
    }

    /**
     * Finds the first extension whose content element has the given name.
     * Extensions are identified by the name of their content element rather
     * than by their uri, so this also works for extensions written by other
     * producers.
     *
     * @param elementName the qualified name of the content element
     * @return the extension, or empty if there is none
     * @since 6.1.0
     */
    public Optional<CTExtension> findExtension(QName elementName) {
        for (CTExtension ext : list.getExtArray()) {
            if (findContent(ext, elementName) != null) {
                return Optional.of(ext);
            }
        }
        return Optional.empty();
    }

    /**
     * Finds the first extension content element with the given name.
     *
     * @param elementName the qualified name of the content element
     * @return the live content element, or empty if there is none
     * @since 6.1.0
     */
    public Optional<XmlObject> findExtensionContent(QName elementName) {
        for (CTExtension ext : list.getExtArray()) {
            XmlObject content = findContent(ext, elementName);
            if (content != null) {
                return Optional.of(content);
            }
        }
        return Optional.empty();
    }

    /**
     * Returns the content element with the given name, creating a new
     * extension with the given uri and a copy of the prototype if there is
     * none yet.
     *
     * @param elementName the qualified name of the content element
     * @param uri the extension uri for a newly created extension
     * @param prototype the content element to copy into a newly created extension,
     *     must be attached to a document and have the same name as elementName
     * @return the live content element
     * @throws IllegalStateException if the prototype doesn't contain the element
     * @since 6.1.0
     */
    public XmlObject getOrCreateExtensionContent(QName elementName, String uri, XmlObject prototype) {
        Optional<XmlObject> existing = findExtensionContent(elementName);
        if (existing.isPresent()) {
            return existing.get();
        }
        addExtension(uri, prototype);
        return findExtensionContent(elementName).orElseThrow(() ->
            new IllegalStateException("The prototype doesn't contain the element " + elementName));
    }

    /**
     * Removes the content element with the given name from its extension.
     * The extension itself is kept, even if it becomes empty.
     *
     * @param elementName the qualified name of the content element
     * @return true if an element was removed
     * @since 6.1.0
     */
    public boolean removeExtensionContent(QName elementName) {
        for (CTExtension ext : list.getExtArray()) {
            try (XmlCursor cur = ext.newCursor()) {
                if (cur.toChild(elementName)) {
                    cur.removeXml();
                    return true;
                }
            }
        }
        return false;
    }

    /**
     * Removes the first extension whose content element has the given name.
     *
     * @param elementName the qualified name of the content element
     * @return true if an extension was removed
     * @since 6.1.0
     */
    public boolean removeExtension(QName elementName) {
        CTExtension[] exts = list.getExtArray();
        for (int i = 0; i < exts.length; i++) {
            if (findContent(exts[i], elementName) != null) {
                list.removeExt(i);
                return true;
            }
        }
        return false;
    }

    private static XmlObject findContent(CTExtension ext, QName elementName) {
        try (XmlCursor cur = ext.newCursor()) {
            for (boolean hasNext = cur.toFirstChild(); hasNext; hasNext = cur.toNextSibling()) {
                if (elementName.equals(cur.getName())) {
                    return cur.getObject();
                }
            }
        }
        return null;
    }
}
