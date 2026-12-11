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

import org.apache.poi.ooxml.util.POIXMLUnits;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Internal;
import org.apache.poi.util.Units;
import org.apache.poi.xddf.usermodel.Angles;
import org.apache.poi.xddf.usermodel.XDDFExtensionList;
import org.apache.poi.xddf.usermodel.XDDFScene3D;
import org.apache.poi.xddf.usermodel.XDDFShape3D;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBodyProperties;

@Beta
public class XDDFBodyProperties {
    private CTTextBodyProperties props;

    @Internal
    protected XDDFBodyProperties(CTTextBodyProperties properties) {
        this.props = properties;
    }

    /**
     * @since 6.1.0
     */
    @Internal
    public static XDDFBodyProperties of(CTTextBodyProperties properties) {
        return properties == null ? null : new XDDFBodyProperties(properties);
    }

    @Internal
    protected CTTextBodyProperties getXmlObject() {
        return props;
    }

    public AnchorType getAnchoring() {
        if (props.isSetAnchor()) {
            return AnchorType.valueOf(props.getAnchor());
        } else {
            return null;
        }
    }

    public void setAnchoring(AnchorType anchor) {
        if (anchor == null) {
            if (props.isSetAnchor()) {
                props.unsetAnchor();
            }
        } else {
            props.setAnchor(anchor.underlying);
        }
    }

    public Boolean isAnchorCentered() {
        if (props.isSetAnchorCtr()) {
            return props.getAnchorCtr();
        } else {
            return false;
        }
    }

    public void setAnchorCentered(Boolean centered) {
        if (centered == null) {
            if (props.isSetAnchorCtr()) {
                props.unsetAnchorCtr();
            }
        } else {
            props.setAnchorCtr(centered);
        }
    }

    public XDDFAutoFit getAutoFit() {
        if (props == null) {
            // no body properties: the default is no explicit autofit settings
            return new XDDFNormalAutoFit();
        }
        if (props.isSetNoAutofit()) {
            return new XDDFNoAutoFit(props.getNoAutofit());
        } else if (props.isSetNormAutofit()) {
            return new XDDFNormalAutoFit(props.getNormAutofit());
        } else if (props.isSetSpAutoFit()) {
            return new XDDFShapeAutoFit(props.getSpAutoFit());
        }
        return new XDDFNormalAutoFit();
    }

    public void setAutoFit(XDDFAutoFit autofit) {
        if (props.isSetNoAutofit()) {
            props.unsetNoAutofit();
        }
        if (props.isSetNormAutofit()) {
            props.unsetNormAutofit();
        }
        if (props.isSetSpAutoFit()) {
            props.unsetSpAutoFit();
        }
        if (autofit instanceof XDDFNoAutoFit xddfNoAutoFit) {
            props.setNoAutofit(xddfNoAutoFit.getXmlObject());
        } else if (autofit instanceof XDDFNormalAutoFit xddfNormalAutoFit) {
            props.setNormAutofit(xddfNormalAutoFit.getXmlObject());
        } else if (autofit instanceof XDDFShapeAutoFit xddfShapeAutoFit) {
            props.setSpAutoFit(xddfShapeAutoFit.getXmlObject());
        }
    }

    public XDDFExtensionList getExtensionList() {
        if (props.isSetExtLst()) {
            return new XDDFExtensionList(props.getExtLst());
        } else {
            return null;
        }
    }

    public void setExtensionList(XDDFExtensionList list) {
        if (list == null) {
            if (props.isSetExtLst()) {
                props.unsetExtLst();
            }
        } else {
            props.setExtLst(list.getXmlObject());
        }
    }

    public Double getBottomInset() {
        if (props.isSetBIns()) {
            return Units.toPoints(POIXMLUnits.parseLength(props.xgetBIns()));
        } else {
            return null;
        }
    }

    public void setBottomInset(Double points) {
        if (points == null || Double.isNaN(points)) {
            if (props.isSetBIns()) {
                props.unsetBIns();
            }
        } else {
            props.setBIns(Units.toEMU(points));
        }
    }

    public Double getLeftInset() {
        if (props.isSetLIns()) {
            return Units.toPoints(POIXMLUnits.parseLength(props.xgetLIns()));
        } else {
            return null;
        }
    }

    public void setLeftInset(Double points) {
        if (points == null || Double.isNaN(points)) {
            if (props.isSetLIns()) {
                props.unsetLIns();
            }
        } else {
            props.setLIns(Units.toEMU(points));
        }
    }

    public Double getRightInset() {
        if (props.isSetRIns()) {
            return Units.toPoints(POIXMLUnits.parseLength(props.xgetRIns()));
        } else {
            return null;
        }
    }

    public void setRightInset(Double points) {
        if (points == null || Double.isNaN(points)) {
            if (props.isSetRIns()) {
                props.unsetRIns();
            }
        } else {
            props.setRIns(Units.toEMU(points));
        }
    }

    public Double getTopInset() {
        if (props.isSetTIns()) {
            return Units.toPoints(POIXMLUnits.parseLength(props.xgetTIns()));
        } else {
            return null;
        }
    }

    public void setTopInset(Double points) {
        if (points == null || Double.isNaN(points)) {
            if (props.isSetTIns()) {
                props.unsetTIns();
            }
        } else {
            props.setTIns(Units.toEMU(points));
        }
    }

    public Boolean hasParagraphSpacing() {
        if (props.isSetSpcFirstLastPara()) {
            return props.getSpcFirstLastPara();
        } else {
            return null;
        }
    }

    public void setParagraphSpacing(Boolean spacing) {
        if (spacing == null) {
            if (props.isSetSpcFirstLastPara()) {
                props.unsetSpcFirstLastPara();
            }
        } else {
            props.setSpcFirstLastPara(spacing);
        }
    }

    public Boolean isRightToLeft() {
        if (props.isSetRtlCol()) {
            return props.getRtlCol();
        } else {
            return false;
        }
    }

    public void setRightToLeft(Boolean rightToLeft) {
        if (rightToLeft == null) {
            if (props.isSetRtlCol()) {
                props.unsetRtlCol();
            }
        } else {
            props.setRtlCol(rightToLeft);
        }
    }

    /**
     * @since 6.1.0
     */
    public TextHorizontalOverflow getHorizontalOverflow() {
        if (props.isSetHorzOverflow()) {
            return TextHorizontalOverflow.valueOf(props.getHorzOverflow());
        } else {
            return null;
        }
    }

    /**
     * @since 6.1.0
     */
    public void setHorizontalOverflow(TextHorizontalOverflow overflow) {
        if (overflow == null) {
            if (props.isSetHorzOverflow()) {
                props.unsetHorzOverflow();
            }
        } else {
            props.setHorzOverflow(overflow.underlying);
        }
    }

    /**
     * @since 6.1.0
     */
    public TextVerticalOverflow getVerticalOverflow() {
        if (props.isSetVertOverflow()) {
            return TextVerticalOverflow.valueOf(props.getVertOverflow());
        } else {
            return null;
        }
    }

    /**
     * @since 6.1.0
     */
    public void setVerticalOverflow(TextVerticalOverflow overflow) {
        if (overflow == null) {
            if (props.isSetVertOverflow()) {
                props.unsetVertOverflow();
            }
        } else {
            props.setVertOverflow(overflow.underlying);
        }
    }

    /**
     * @since 6.1.0
     */
    public TextVerticalType getVerticalType() {
        if (props.isSetVert()) {
            return TextVerticalType.valueOf(props.getVert());
        } else {
            return null;
        }
    }

    /**
     * @since 6.1.0
     */
    public void setVerticalType(TextVerticalType type) {
        if (type == null) {
            if (props.isSetVert()) {
                props.unsetVert();
            }
        } else {
            props.setVert(type.underlying);
        }
    }

    /**
     * @since 6.1.0
     */
    public TextShapeType getTextShape() {
        if (props.isSetPrstTxWarp()) {
            return TextShapeType.valueOf(props.getPrstTxWarp().getPrst());
        } else {
            return null;
        }
    }

    /**
     * @since 6.1.0
     */
    public void setTextShape(TextShapeType shape) {
        if (shape == null) {
            if (props.isSetPrstTxWarp()) {
                props.unsetPrstTxWarp();
            }
        } else if (props.isSetPrstTxWarp()) {
            props.getPrstTxWarp().setPrst(shape.underlying);
        } else {
            props.addNewPrstTxWarp().setPrst(shape.underlying);
        }
    }

    /**
     * @return the preset text warp with its adjust values, or null if unset
     * @since 6.1.0
     */
    public XDDFPresetTextShape getPresetTextShape() {
        return XDDFPresetTextShape.of(props.getPrstTxWarp());
    }

    /**
     * @param presetTextShape the preset text warp, or null to unset
     * @since 6.1.0
     */
    public void setPresetTextShape(XDDFPresetTextShape presetTextShape) {
        if (presetTextShape == null) {
            if (props.isSetPrstTxWarp()) {
                props.unsetPrstTxWarp();
            }
        } else {
            props.setPrstTxWarp(presetTextShape.getXmlObject());
        }
    }

    /**
     * @return the 3D scene of this text body, or null if unset
     * @since 6.1.0
     */
    public XDDFScene3D getScene3D() {
        return XDDFScene3D.of(props.getScene3D());
    }

    /**
     * @return the 3D scene of this text body, creating it if necessary
     * @since 6.1.0
     */
    public XDDFScene3D getOrCreateScene3D() {
        return XDDFScene3D.of(props.isSetScene3D() ? props.getScene3D() : props.addNewScene3D());
    }

    /**
     * @return the shape 3D properties of this text body, or null if unset
     * @since 6.1.0
     */
    public XDDFShape3D getShape3D() {
        return XDDFShape3D.of(props.getSp3D());
    }

    /**
     * @return the shape 3D properties of this text body, creating them if necessary.
     *     The {@code sp3d} element replaces a {@code flatTx} element.
     * @since 6.1.0
     */
    public XDDFShape3D getOrCreateShape3D() {
        if (!props.isSetSp3D()) {
            if (props.isSetFlatTx()) {
                props.unsetFlatTx();
            }
            props.addNewSp3D();
        }
        return XDDFShape3D.of(props.getSp3D());
    }

    /**
     * @return the flat text settings of this text body, or null if unset
     * @since 6.1.0
     */
    public XDDFFlatText getFlatText() {
        return XDDFFlatText.of(props.getFlatTx());
    }

    /**
     * @return the flat text settings of this text body, creating them if necessary.
     *     The {@code flatTx} element replaces a {@code sp3d} element.
     * @since 6.1.0
     */
    public XDDFFlatText getOrCreateFlatText() {
        if (!props.isSetFlatTx()) {
            if (props.isSetSp3D()) {
                props.unsetSp3D();
            }
            props.addNewFlatTx();
        }
        return XDDFFlatText.of(props.getFlatTx());
    }

    /**
     * @since 6.1.0
     */
    public TextWrappingType getTextWrapping() {
        if (props.isSetWrap()) {
            return TextWrappingType.valueOf(props.getWrap());
        } else {
            return null;
        }
    }

    /**
     * @since 6.1.0
     */
    public void setTextWrapping(TextWrappingType wrapping) {
        if (wrapping == null) {
            if (props.isSetWrap()) {
                props.unsetWrap();
            }
        } else {
            props.setWrap(wrapping.underlying);
        }
    }

    /**
     * @return the rotation of the text body in degrees, or null if unset
     * @since 6.1.0
     */
    public Double getTextRotation() {
        return props.isSetRot() ? Angles.attributeToDegrees(props.getRot()) : null;
    }

    /**
     * @param rotation the rotation in degrees, or null to unset
     * @since 6.1.0
     */
    public void setTextRotation(Double rotation) {
        if (rotation == null) {
            if (props.isSetRot()) {
                props.unsetRot();
            }
        } else {
            props.setRot(Angles.degreesToAttribute(rotation));
        }
    }

    /**
     * @return the number of text columns, or null if unset
     * @since 6.1.0
     */
    public Integer getColumnCount() {
        return props.isSetNumCol() ? props.getNumCol() : null;
    }

    /**
     * @param count the number of text columns (1-16), or null to unset
     * @since 6.1.0
     */
    public void setColumnCount(Integer count) {
        if (count == null) {
            if (props.isSetNumCol()) {
                props.unsetNumCol();
            }
        } else if (count < 1 || 16 < count) {
            throw new IllegalArgumentException("Minimum inclusive: 1. Maximum inclusive: 16.");
        } else {
            props.setNumCol(count);
        }
    }

    /**
     * @return the space between text columns in points, or null if unset
     * @since 6.1.0
     */
    public Double getColumnSpacing() {
        return props.isSetSpcCol() ? Units.toPoints(props.getSpcCol()) : null;
    }

    /**
     * @param points the space between text columns in points, or null to unset
     * @since 6.1.0
     */
    public void setColumnSpacing(Double points) {
        if (points == null) {
            if (props.isSetSpcCol()) {
                props.unsetSpcCol();
            }
        } else {
            props.setSpcCol(Units.toEMU(points));
        }
    }

    /**
     * @since 6.1.0
     */
    public Boolean isFromWordArt() {
        return props.isSetFromWordArt() ? props.getFromWordArt() : null;
    }

    /**
     * @since 6.1.0
     */
    public void setFromWordArt(Boolean fromWordArt) {
        if (fromWordArt == null) {
            if (props.isSetFromWordArt()) {
                props.unsetFromWordArt();
            }
        } else {
            props.setFromWordArt(fromWordArt);
        }
    }

    /**
     * @since 6.1.0
     */
    public Boolean isForceAntiAlias() {
        return props.isSetForceAA() ? props.getForceAA() : null;
    }

    /**
     * @since 6.1.0
     */
    public void setForceAntiAlias(Boolean forceAA) {
        if (forceAA == null) {
            if (props.isSetForceAA()) {
                props.unsetForceAA();
            }
        } else {
            props.setForceAA(forceAA);
        }
    }

    /**
     * @since 6.1.0
     */
    public Boolean isUpright() {
        return props.isSetUpright() ? props.getUpright() : null;
    }

    /**
     * @since 6.1.0
     */
    public void setUpright(Boolean upright) {
        if (upright == null) {
            if (props.isSetUpright()) {
                props.unsetUpright();
            }
        } else {
            props.setUpright(upright);
        }
    }

    /**
     * @since 6.1.0
     */
    public Boolean isCompatibleLineSpacing() {
        return props.isSetCompatLnSpc() ? props.getCompatLnSpc() : null;
    }

    /**
     * @since 6.1.0
     */
    public void setCompatibleLineSpacing(Boolean compatLnSpc) {
        if (compatLnSpc == null) {
            if (props.isSetCompatLnSpc()) {
                props.unsetCompatLnSpc();
            }
        } else {
            props.setCompatLnSpc(compatLnSpc);
        }
    }
}
