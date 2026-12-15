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

import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTConnection;
import org.openxmlformats.schemas.drawingml.x2006.main.CTNonVisualConnectorProperties;

/**
 * The non-visual connector properties of a drawing element.
 *
 * @since 6.1.0
 */
@Beta
public class XDDFNonVisualConnectorProperties {
    private final CTNonVisualConnectorProperties props;

    @Internal
    public XDDFNonVisualConnectorProperties(CTNonVisualConnectorProperties props) {
        this.props = props;
    }

    @Internal
    public static XDDFNonVisualConnectorProperties of(CTNonVisualConnectorProperties props) {
        return props == null ? null : new XDDFNonVisualConnectorProperties(props);
    }

    @Internal
    public static XDDFNonVisualConnectorProperties of(XmlObject object) {
        return object instanceof CTNonVisualConnectorProperties props
            ? new XDDFNonVisualConnectorProperties(props)
            : null;
    }

    @Internal
    public CTNonVisualConnectorProperties getXmlObject() {
        return props;
    }

    /**
     * @return the start connection, or null if unset
     */
    public XDDFConnection getStartConnection() {
        return props.isSetStCxn() ? new XDDFConnection(props.getStCxn()) : null;
    }

    /**
     * @return the start connection, creating it if necessary
     */
    public XDDFConnection getOrCreateStartConnection() {
        return new XDDFConnection(props.isSetStCxn() ? props.getStCxn() : props.addNewStCxn());
    }

    public void unsetStartConnection() {
        if (props.isSetStCxn()) {
            props.unsetStCxn();
        }
    }

    /**
     * @return the end connection, or null if unset
     */
    public XDDFConnection getEndConnection() {
        return props.isSetEndCxn() ? new XDDFConnection(props.getEndCxn()) : null;
    }

    /**
     * @return the end connection, creating it if necessary
     */
    public XDDFConnection getOrCreateEndConnection() {
        return new XDDFConnection(props.isSetEndCxn() ? props.getEndCxn() : props.addNewEndCxn());
    }

    public void unsetEndConnection() {
        if (props.isSetEndCxn()) {
            props.unsetEndCxn();
        }
    }

    public XDDFExtensionList getExtensionList() {
        return props.isSetExtLst() ? new XDDFExtensionList(props.getExtLst()) : null;
    }

    public XDDFExtensionList getOrCreateExtensionList() {
        return new XDDFExtensionList(props.isSetExtLst() ? props.getExtLst() : props.addNewExtLst());
    }
}
