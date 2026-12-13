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

package org.apache.poi.ooxml;

import java.util.Collections;
import java.util.HashMap;
import java.util.Map;

import org.apache.poi.openxml4j.opc.PackageNamespaces;
import org.apache.xmlbeans.XmlOptions;

public class POIXMLTypeLoader {

    public static final XmlOptions DEFAULT_XML_OPTIONS;
    static {
        DEFAULT_XML_OPTIONS = new XmlOptions();
        DEFAULT_XML_OPTIONS.setSaveOuter();
        DEFAULT_XML_OPTIONS.setUseDefaultNamespace();
        DEFAULT_XML_OPTIONS.setSaveAggressiveNamespaces();
        DEFAULT_XML_OPTIONS.setCharacterEncoding("UTF-8");
        DEFAULT_XML_OPTIONS.setDisallowDocTypeDeclaration(true);
        DEFAULT_XML_OPTIONS.setEntityExpansionLimit(1);
        DEFAULT_XML_OPTIONS.setLoadStripProcinsts(true);
        DEFAULT_XML_OPTIONS.setLoadStripComments(true);

        // JAXP is used for parsing
        // so only user code using XmlObject/XmlToken.Factory.parse
        // directly can bypass the entity check, which is probably unlikely (... and not within our responsibility :)) 
        // DEFAULT_XML_OPTIONS.setLoadEntityBytesLimit(4096);
        
        // POI is not thread-safe - so we can switch to unsynchronized xmlbeans mode - see #61350
        // Update: disabled again for now as it caused strange NPEs and other problems
        // when reading properties in separate workbooks in multiple threads
        // DEFAULT_XML_OPTIONS.setUnsynchronized();

        Map<String, String> map = new HashMap<>();
        map.put(OOXMLNamespaces.NS_DRAWINGML, "a");
        map.put(OOXMLNamespaces.NS_CHART, "c");
        map.put(OOXMLNamespaces.NS_DRAWINGML_WORDPROCESSING_DRAWING, "wp");
        map.put(PackageNamespaces.MARKUP_COMPATIBILITY, "ve");
        map.put(OOXMLNamespaces.NS_OFFICE_DOCUMENT_MATH, "m");
        map.put(OOXMLNamespaces.NS_OFFICE_DOCUMENT_RELATIONSHIPS, "r");
        map.put(OOXMLNamespaces.NS_OFFICE_DOCUMENT_DOC_PROPS_VTYPES, "vt");
        map.put(OOXMLNamespaces.NS_PRESENTATIONML, "p");
        map.put(OOXMLNamespaces.NS_WORDPROCESSINGML, "w");
        map.put(MicrosoftNamespaces.NS_WORD_2006_WORDML, "wne");
        map.put(MicrosoftNamespaces.URN_OFFICE, "o");
        map.put(MicrosoftNamespaces.URN_EXCEL, "x");
        map.put(MicrosoftNamespaces.URN_WORD, "w10");
        map.put(MicrosoftNamespaces.URN_VML, "v");
        map.put(MicrosoftNamespaces.NS_WORD_2010_WORDML, "w14");
        map.put(MicrosoftNamespaces.NS_WORD_2012_WORDML, "w15");
        map.put(MicrosoftNamespaces.NS_DRAWING_2012_CHART, "c15");
        DEFAULT_XML_OPTIONS.setSaveSuggestedPrefixes(Collections.unmodifiableMap(map));
    }
}
