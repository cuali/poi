/*
 *  ====================================================================
 *    Licensed to the Apache Software Foundation (ASF) under one or more
 *    contributor license agreements.  See the NOTICE file distributed with
 *    this work for additional information regarding copyright ownership.
 *    The ASF licenses this file to You under the Apache License, Version 2.0
 *    (the "License"); you may not use this file except in compliance with
 *    the License.  You may obtain a copy of the License at
 *
 *        http://www.apache.org/licenses/LICENSE-2.0
 *
 *    Unless required by applicable law or agreed to in writing, software
 *    distributed under the License is distributed on an "AS IS" BASIS,
 *    WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 *    See the License for the specific language governing permissions and
 *    limitations under the License.
 * ====================================================================
 */

package org.apache.poi.xslf.usermodel;

import java.awt.Color;
import java.awt.geom.Rectangle2D;
import java.util.Optional;

import org.apache.logging.log4j.Logger;
import org.apache.poi.logging.PoiLogManager;
import org.apache.poi.openxml4j.opc.PackagePart;
import org.apache.poi.sl.draw.DrawPaint;
import org.apache.poi.sl.draw.geom.CustomGeometry;
import org.apache.poi.sl.draw.geom.Guide;
import org.apache.poi.sl.draw.geom.PresetGeometries;
import org.apache.poi.sl.usermodel.FillStyle;
import org.apache.poi.sl.usermodel.LineDecoration;
import org.apache.poi.sl.usermodel.LineDecoration.DecorationShape;
import org.apache.poi.sl.usermodel.LineDecoration.DecorationSize;
import org.apache.poi.sl.usermodel.PaintStyle;
import org.apache.poi.sl.usermodel.PaintStyle.SolidPaint;
import org.apache.poi.sl.usermodel.ShapeType;
import org.apache.poi.sl.usermodel.SimpleShape;
import org.apache.poi.sl.usermodel.StrokeStyle;
import org.apache.poi.sl.usermodel.StrokeStyle.LineCap;
import org.apache.poi.sl.usermodel.StrokeStyle.LineCompound;
import org.apache.poi.sl.usermodel.StrokeStyle.LineDash;
import org.apache.poi.util.Beta;
import org.apache.poi.util.Units;
import org.apache.poi.xddf.usermodel.CompoundLine;
import org.apache.poi.xddf.usermodel.LineEndLength;
import org.apache.poi.xddf.usermodel.LineEndType;
import org.apache.poi.xddf.usermodel.LineEndWidth;
import org.apache.poi.xddf.usermodel.PresetGeometry;
import org.apache.poi.xddf.usermodel.PresetLineDash;
import org.apache.poi.xddf.usermodel.XDDFCustomGeometry2D;
import org.apache.poi.xddf.usermodel.XDDFEffectList;
import org.apache.poi.xddf.usermodel.XDDFEffectStyle;
import org.apache.poi.xddf.usermodel.XDDFGeometryGuide;
import org.apache.poi.xddf.usermodel.XDDFColor;
import org.apache.poi.xddf.usermodel.XDDFFillProperties;
import org.apache.poi.xddf.usermodel.XDDFColorSchemeBased;
import org.apache.poi.xddf.usermodel.XDDFLineEndProperties;
import org.apache.poi.xddf.usermodel.XDDFLineProperties;
import org.apache.poi.xddf.usermodel.XDDFNoFillProperties;
import org.apache.poi.xddf.usermodel.XDDFSolidFillProperties;
import org.apache.poi.xddf.usermodel.XDDFLineStyleList;
import org.apache.poi.xddf.usermodel.XDDFOuterShadowEffect;
import org.apache.poi.xddf.usermodel.XDDFPoint2D;
import org.apache.poi.xddf.usermodel.XDDFPositiveSize2D;
import org.apache.poi.xddf.usermodel.XDDFPresetGeometry2D;
import org.apache.poi.xddf.usermodel.XDDFPicture;
import org.apache.poi.xddf.usermodel.XDDFPictureFillProperties;
import org.apache.poi.xddf.usermodel.XDDFPresetLineDash;
import org.apache.poi.xddf.usermodel.XDDFShapeProperties;
import org.apache.poi.xddf.usermodel.XDDFShapeStyle;
import org.apache.poi.xddf.usermodel.XDDFStyleMatrix;
import org.apache.poi.xddf.usermodel.XDDFStyleMatrixReference;
import org.apache.poi.xddf.usermodel.XDDFThemeElements;
import org.apache.poi.xddf.usermodel.XDDFTransform2D;
import org.apache.poi.xslf.model.PropertyFetcher;
import org.apache.poi.xslf.usermodel.XSLFPropertiesDelegate.XSLFEffectProperties;
import org.apache.poi.xslf.usermodel.XSLFPropertiesDelegate.XSLFFillProperties;
import org.apache.poi.xslf.usermodel.XSLFPropertiesDelegate.XSLFGeometryProperties;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTShapeProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTransform2D;

/**
 * Represents a single (non-group) shape in a .pptx slide show
 */
@Beta
public abstract class XSLFSimpleShape extends XSLFShape
    implements SimpleShape<XSLFShape,XSLFTextParagraph> {
    private static final Logger LOG = PoiLogManager.getLogger(XSLFSimpleShape.class);

    /* package */XSLFSimpleShape(XmlObject shape, XSLFSheet sheet) {
        super(shape,sheet);
    }

    @Override
    public void setShapeType(ShapeType type) {
        XSLFGeometryProperties gp = XSLFPropertiesDelegate.getGeometryDelegate(getShapeProperties());
        if (gp == null) {
            return;
        }
        if (gp.isSetCustGeom()) {
            // TODO: remove when XSLFGeometryProperties.unsetCustGeom is removed,
            //  getOrCreatePresetGeometry unsets the rival geometry as well
            gp.unsetCustGeom();
        }
        PresetGeometry preset = (type == null) ? null : PresetGeometry.fromOoxmlId(type.ooxmlId);
        if (preset != null) {
            gp.getOrCreatePresetGeometry().setGeometry(preset);
        }
    }

    @Override
    public ShapeType getShapeType(){
        XSLFGeometryProperties gp = XSLFPropertiesDelegate.getGeometryDelegate(getShapeProperties());
        XDDFPresetGeometry2D presetGeom = gp == null ? null : gp.getPresetGeometry();
        if (presetGeom == null || presetGeom.getGeometry() == null) {
            return null;
        }
        return shapeTypeFromOoxmlId(presetGeom.getGeometry().getOoxmlId());
    }

    private static ShapeType shapeTypeFromOoxmlId(int ooxmlId) {
        for (ShapeType st : ShapeType.values()) {
            if (st.ooxmlId == ooxmlId) {
                return st;
            }
        }
        return ShapeType.NOT_PRIMITIVE;
    }

    protected CTTransform2D getXfrm(boolean create) {
        PropertyFetcher<CTTransform2D> fetcher = new PropertyFetcher<CTTransform2D>() {
            @Override
            public boolean fetch(XSLFShape shape) {
                XmlObject xo = shape.getShapeProperties();
                if (xo instanceof CTShapeProperties spr && spr.isSetXfrm()) {
                    setValue(spr.getXfrm());
                    return true;
                }
                return false;
            }
        };
        fetchShapeProperty(fetcher);

        CTTransform2D xfrm = fetcher.getValue();
        if (!create || xfrm != null) {
            return xfrm;
        } else {
            XmlObject xo = getShapeProperties();
            if (xo instanceof CTShapeProperties spr) {
                return spr.addNewXfrm();
            } else {
                // ... group shapes have their own getXfrm()
                LOG.atWarn().log("{} doesn't have xfrm element.", getClass());
                return null;
            }
        }
    }

    /**
     * @since 6.1.0
     */
    protected XDDFTransform2D getDrawingXfrm(boolean create) {
        return XDDFTransform2D.of(getXfrm(create));
    }

    @Override
    public Rectangle2D getAnchor() {

        var xfrm = getDrawingXfrm(false);
        if (xfrm == null || xfrm.getOffset() == null) {
            return null;
        }

        double x = Units.toPoints(xfrm.getOffset().getX());
        double y = Units.toPoints(xfrm.getOffset().getY());
        double cx = Units.toPoints(xfrm.getExtension().getX());
        double cy = Units.toPoints(xfrm.getExtension().getY());
        return new Rectangle2D.Double(x, y, cx, cy);
    }

    @Override
    public void setAnchor(Rectangle2D anchor) {
        var xfrm = getDrawingXfrm(true);
        if (xfrm == null) {
            return;
        }
        xfrm.setOffset(new XDDFPoint2D(Units.toEMU(anchor.getX()), Units.toEMU(anchor.getY())));
        xfrm.setExtension(new XDDFPositiveSize2D(
                Units.toEMU(anchor.getWidth()), Units.toEMU(anchor.getHeight())));
    }

    @Override
    public void setRotation(double theta) {
        var xfrm = getDrawingXfrm(true);
        if (xfrm != null) {
            xfrm.setRotation(theta);
        }
    }

    @Override
    public double getRotation() {
        var xfrm = getDrawingXfrm(false);
        return (xfrm == null || xfrm.getRotation() == null) ? 0 : xfrm.getRotation();
    }

    @Override
    public void setFlipHorizontal(boolean flip) {
        var xfrm = getDrawingXfrm(true);
        if (xfrm != null) {
            xfrm.setFlipHorizontal(flip);
        }
    }

    @Override
    public void setFlipVertical(boolean flip) {
        var xfrm = getDrawingXfrm(true);
        if (xfrm != null) {
            xfrm.setFlipVertical(flip);
        }
    }

    @Override
    public boolean getFlipHorizontal() {
        var xfrm = getDrawingXfrm(false);
        return xfrm != null && Boolean.TRUE.equals(xfrm.getFlipHorizontal());
    }

    @Override
    public boolean getFlipVertical() {
        var xfrm = getDrawingXfrm(false);
        return xfrm != null && Boolean.TRUE.equals(xfrm.getFlipVertical());
    }


    /**
     * Get default line properties defined in the theme (if any).
     * Used internally to resolve shape properties.
     *
     * @return line properties from the theme of null
     */
    private XDDFLineProperties getDefaultLineProperties() {
        XDDFShapeStyle style = getDrawingSpStyle();
        if (style == null) {
            return null;
        }
        XDDFStyleMatrixReference lnRef = style.getLineReference();
        if (lnRef == null) {
            return null;
        }
        // 1-based index of a line style within the style matrix
        int idx = Math.toIntExact(lnRef.getIndex());

        XSLFTheme theme = getSheet().getTheme();
        if (theme == null) {
            return null;
        }
        XDDFThemeElements styles = theme.getDrawingTheme().getThemeElements();
        if (styles == null) {
            return null;
        }
        XDDFStyleMatrix styleMatrix = styles.getFormatScheme();
        if (styleMatrix == null) {
            return null;
        }
        XDDFLineStyleList lineStyles = styleMatrix.getLineStyleList();
        if (lineStyles == null || lineStyles.size() < idx) {
            return null;
        }

        return lineStyles.getLine(idx - 1);
    }

    /**
    * @param color  the color to paint the shape outline.
     * A {@code null} value turns off the shape outline.
     */
    public void setLineColor(Color color) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }

        if (color == null) {
            ln.setFillProperties(new XDDFNoFillProperties());
        } else {
            ln.setFillProperties(new XDDFSolidFillProperties());
            // XmlBeans copies the fill into the document, so operate on the attached copy
            XDDFSolidFillProperties fill = (XDDFSolidFillProperties) ln.getFillProperties();
            XDDFColor fillColor = fill.getColor();
            var phClr = fillColor instanceof XDDFColorSchemeBased scheme ? scheme.getSchemeColor() : null;
            XSLFColor col = new XSLFColor(fill.getXmlObject(), getSheet().getTheme(), phClr, getSheet());
            col.setColor(color);
        }
    }

    /**
     *
     * @return the color of the shape outline or {@code null}
     * if outline is turned off
     */
    @SuppressWarnings("WeakerAccess")
    public Color getLineColor() {
        PaintStyle ps = getLinePaint();
        if (ps instanceof SolidPaint sp) {
            return sp.getSolidColor().getColor();
        }
        return null;
    }

    @SuppressWarnings("WeakerAccess")
    protected PaintStyle getLinePaint() {
        XSLFSheet sheet = getSheet();
        final XSLFTheme theme = sheet.getTheme();
        final boolean hasPlaceholder = getPlaceholder() != null;
        PropertyFetcher<PaintStyle> fetcher = new PropertyFetcher<PaintStyle>() {
            @Override
            public boolean fetch(XSLFShape shape) {
                XDDFLineProperties ln = getLn(shape, false);
                XSLFFillProperties fp = XSLFPropertiesDelegate.getFillDelegate(ln == null ? null : ln.getXmlObject());

                if (fp != null && fp.isSetNoFill()) {
                    setValue(null);
                    return true;
                }

                PackagePart pp = shape.getSheet().getPackagePart();
                PaintStyle paint = selectPaint(fp, null, pp, theme, hasPlaceholder);
                if (paint != null) {
                    setValue(paint);
                    return true;
                }

                XDDFShapeStyle style = shape.getDrawingSpStyle();
                if (style != null && style.getLineReference() != null) {
                    fp = XSLFPropertiesDelegate.getFillDelegate(style.getLineReference().getXmlObject());
                    paint = selectPaint(fp, null, pp, theme, hasPlaceholder);

                    // line color was not found, check if it is defined in the theme
                    if (paint == null) {
                        paint = getThemePaint(style, pp);
                    }
                }

                if (paint != null) {
                    setValue(paint);
                    return true;
                }

                return false;
            }

            PaintStyle getThemePaint(XDDFShapeStyle style, PackagePart pp) {
                // get a reference to a line style within the style matrix.
                XDDFStyleMatrixReference lnRef = style.getLineReference();
                if (lnRef == null) {
                    return null;
                }
                int idx = Math.toIntExact(lnRef.getIndex());
                var phClr = lnRef.getXmlObject().getSchemeClr();
                if(idx <= 0){
                    return null;
                }

                XDDFLineProperties props = theme.getDrawingTheme().getThemeElements().getFormatScheme()
                    .getLineStyleList().getLine(idx - 1);
                XSLFFillProperties fp = XSLFPropertiesDelegate.getFillDelegate(props.getXmlObject());
                return selectPaint(fp, phClr, pp, theme, hasPlaceholder);
            }
        };
        fetchShapeProperty(fetcher);

        return fetcher.getValue();
    }

    /**
     *
     * @param width line width in points. {@code 0} means no line
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineWidth(double width) {
        XDDFLineProperties lnPr = getLn(this, true);
        if (lnPr == null) {
            return;
        }

        if (width == 0.) {
            lnPr.setWidth(null);
            lnPr.setFillProperties(new XDDFNoFillProperties());
        } else {
            if (lnPr.getFillProperties() instanceof XDDFNoFillProperties) {
                lnPr.setFillProperties(null);
            }
            lnPr.setWidth(width);
        }
    }

    /**
     * @return line width in points. {@code 0} means no line.
     */
    @SuppressWarnings("WeakerAccess")
    public double getLineWidth() {
        PropertyFetcher<Double> fetcher = new PropertyFetcher<Double>() {
            @Override
            public boolean fetch(XSLFShape shape) {
                XDDFLineProperties ln = getLn(shape, false);
                if (ln != null) {
                    if (ln.getFillProperties() instanceof XDDFNoFillProperties) {
                        setValue(0.);
                        return true;
                    }

                    if (ln.getWidth() != null) {
                        setValue(ln.getWidth());
                        return true;
                    }
                }
                return false;
            }
        };
        fetchShapeProperty(fetcher);

        double lineWidth = 0;
        if (fetcher.getValue() == null) {
            XDDFLineProperties defaultLn = getDefaultLineProperties();
            if (defaultLn != null && defaultLn.getWidth() != null) {
                lineWidth = defaultLn.getWidth();
            }
        } else {
            lineWidth = fetcher.getValue();
        }

        return lineWidth;
    }


    /**
     * @param compound set the line compound style
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineCompound(LineCompound compound) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.setCompoundLine(compound == null ? null : CompoundLine.valueOf(compound.name()));
    }

    /**
     * @return the line compound
     */
    @SuppressWarnings("WeakerAccess")
    public LineCompound getLineCompound() {
        PropertyFetcher<LineCompound> fetcher = new PropertyFetcher<LineCompound>() {
            @Override
            public boolean fetch(XSLFShape shape) {
                XDDFLineProperties ln = getLn(shape, false);
                if (ln != null && ln.getCompoundLine() != null) {
                    setValue(LineCompound.valueOf(ln.getCompoundLine().name()));
                    return true;
                }
                return false;
            }
        };
        fetchShapeProperty(fetcher);

        LineCompound cmpd = fetcher.getValue();
        if (cmpd == null) {
            XDDFLineProperties defaultLn = getDefaultLineProperties();
            if (defaultLn != null && defaultLn.getCompoundLine() != null) {
                return LineCompound.valueOf(defaultLn.getCompoundLine().name());
            }
        }

        return cmpd;
    }

    /**
     *
     * @param dash a preset line dashing scheme to stroke thr shape outline
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineDash(LineDash dash) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.setPresetDash(dash == null ? null : new XDDFPresetLineDash(PresetLineDash.fromOoxmlId(dash.ooxmlId)));
    }

    /**
     * @return  a preset line dashing scheme to stroke the shape outline
     */
    @SuppressWarnings("WeakerAccess")
    public LineDash getLineDash() {

        PropertyFetcher<LineDash> fetcher = new PropertyFetcher<LineDash>() {
            @Override
            public boolean fetch(XSLFShape shape) {
                XDDFLineProperties ln = getLn(shape, false);
                if (ln == null || ln.getPresetDash() == null) {
                    return false;
                }

                setValue(LineDash.fromOoxmlId(ln.getPresetDash().getValue().toOoxml().intValue()));
                return true;
            }
        };
        fetchShapeProperty(fetcher);

        LineDash dash = fetcher.getValue();
        if (dash == null) {
            XDDFLineProperties defaultLn = getDefaultLineProperties();
            if (defaultLn != null && defaultLn.getPresetDash() != null) {
                dash = LineDash.fromOoxmlId(defaultLn.getPresetDash().getValue().toOoxml().intValue());
            }
        }
        return dash;
    }

    /**
     *
     * @param cap the line end cap style
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineCap(LineCap cap) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }

        ln.setLineCap(cap == null ? null : org.apache.poi.xddf.usermodel.LineCap.valueOf(cap.name()));
    }

    /**
     *
     * @return the line end cap style
     */
    @SuppressWarnings("WeakerAccess")
    public LineCap getLineCap() {
        PropertyFetcher<LineCap> fetcher = new PropertyFetcher<LineCap>() {
            @Override
            public boolean fetch(XSLFShape shape) {
                XDDFLineProperties ln = getLn(shape, false);
                if (ln != null && ln.getLineCap() != null) {
                    setValue(LineCap.fromOoxmlId(ln.getLineCap().toOoxml().intValue()));
                    return true;
                }
                return false;
            }
        };
        fetchShapeProperty(fetcher);

        LineCap cap = fetcher.getValue();
        if (cap == null) {
            XDDFLineProperties defaultLn = getDefaultLineProperties();
            if (defaultLn != null && defaultLn.getLineCap() != null) {
                cap = LineCap.fromOoxmlId(defaultLn.getLineCap().toOoxml().intValue());
            }
        }
        return cap;
    }

    @Override
    public void setFillColor(Color color) {
        XDDFShapeProperties spPr = getDrawingShapeProperties();
        if (spPr == null) {
            return;
        }
        if (color == null) {
            spPr.setFillProperties(new XDDFNoFillProperties());
        } else {
            if (!(spPr.getFillProperties() instanceof XDDFSolidFillProperties)) {
                spPr.setFillProperties(new XDDFSolidFillProperties());
            }
            // XmlBeans copies the fill into the document, so operate on the attached copy
            XDDFSolidFillProperties fill = (XDDFSolidFillProperties) spPr.getFillProperties();
            XDDFColor fillColor = fill.getColor();
            var phClr = fillColor instanceof XDDFColorSchemeBased scheme ? scheme.getSchemeColor() : null;
            XSLFColor col = new XSLFColor(fill.getXmlObject(), getSheet().getTheme(), phClr, getSheet());
            col.setColor(color);
        }
    }

    @Override
    public Color getFillColor() {
        PaintStyle ps = getFillPaint();
        if (ps instanceof SolidPaint sp) {
            return DrawPaint.applyColorTransform(sp.getSolidColor());
        }
        return null;
    }

    /**
     * @return shadow of this shape or null if shadow is disabled
     */
    @Override
    public XSLFShadow getShadow() {
        PropertyFetcher<Optional<XDDFOuterShadowEffect>> fetcher = new PropertyFetcher<>() {
            @Override
            public boolean fetch(XSLFShape shape) {
                XSLFEffectProperties ep = XSLFPropertiesDelegate.getEffectDelegate(shape.getShapeProperties());
                XDDFEffectList effectList = ep == null ? null : ep.getEffectList();
                if (effectList != null) {
                    XDDFOuterShadowEffect obj = effectList.getOuterShadow();
                    setValue(obj == null ? Optional.empty() : Optional.of(obj));
                    return true;
                }
                return false;
            }
        };
        fetchShapeProperty(fetcher);

        Optional<XDDFOuterShadowEffect> obj = fetcher.getValue();
        if (obj == null) {
            // fill color was not found, check if it is defined in the theme
            XDDFShapeStyle style = getDrawingSpStyle();
            XDDFStyleMatrixReference effectRef = style == null ? null : style.getEffectReference();
            if (effectRef != null) {
                // 1-based index of a shadow style within the style matrix
                int idx;
                try {
                    idx = Math.toIntExact(effectRef.getIndex());
                } catch (ArithmeticException e) {
                    throw new IllegalStateException("Int overflow with effect ref id " + effectRef.getIndex());
                }
                if(idx != 0) {
                    XDDFEffectStyle ef = getSheet().getTheme().getDrawingTheme().getThemeElements()
                        .getFormatScheme().getEffectStyle(idx - 1);
                    XDDFEffectList effectList = ef.getEffectList();
                    XDDFOuterShadowEffect shadow = effectList == null ? null : effectList.getOuterShadow();
                    obj = shadow == null ? Optional.empty() : Optional.of(shadow);
                }
            }
        }
        return (obj == null || obj.isEmpty()) ? null : new XSLFShadow(obj.get(), this);
    }

    /**
     * @return definition of the shape geometry
     */
    @Override
    public CustomGeometry getGeometry() {
        XSLFGeometryProperties gp = XSLFPropertiesDelegate.getGeometryDelegate(getShapeProperties());

        if (gp == null) {
            return null;
        }

        CustomGeometry geom;
        PresetGeometries dict = PresetGeometries.getInstance();
        if(gp.isSetPrstGeom()){
            String name = gp.getPresetGeometry().getGeometry().getOoxmlName();
            geom = dict.get(name);
            if(geom == null) {
                throw new IllegalStateException("Unknown shape geometry: " + name + ", available geometries are: " + dict.keySet());
            }
        } else if (gp.isSetCustGeom()){
            geom = XSLFGeometryConverter.convert(XDDFCustomGeometry2D.of(gp.getCustGeom()));
        } else {
            geom = dict.get("rect");
        }
        return geom;
    }

    @Override
    void copy(XSLFShape sh){
        super.copy(sh);

        XSLFSimpleShape s = (XSLFSimpleShape)sh;

        Color srsSolidFill = s.getFillColor();
        Color tgtSoliFill = getFillColor();
        if(srsSolidFill != null && !srsSolidFill.equals(tgtSoliFill)){
            setFillColor(srsSolidFill);
        }

        XDDFShapeProperties spPr = getDrawingShapeProperties();
        XDDFFillProperties fp = spPr == null ? null : spPr.getFillProperties();
        if (fp instanceof XDDFPictureFillProperties blipFill) {
            XDDFPicture picture = blipFill.getPicture();
            if (picture != null) {
                String blipId = picture.getEmbedId();
                String relId = getSheet().importBlip(blipId, s.getSheet());
                picture.setEmbedId(relId);
            }
        }

        Color srcLineColor = s.getLineColor();
        Color tgtLineColor = getLineColor();
        if(srcLineColor != null && !srcLineColor.equals(tgtLineColor)) {
            setLineColor(srcLineColor);
        }

        double srcLineWidth = s.getLineWidth();
        double tgtLineWidth = getLineWidth();
        if(srcLineWidth != tgtLineWidth) {
            setLineWidth(srcLineWidth);
        }

        LineDash srcLineDash = s.getLineDash();
        LineDash tgtLineDash = getLineDash();
        if(srcLineDash != null && srcLineDash != tgtLineDash) {
            setLineDash(srcLineDash);
        }

        LineCap srcLineCap = s.getLineCap();
        LineCap tgtLineCap = getLineCap();
        if(srcLineCap != null && srcLineCap != tgtLineCap) {
            setLineCap(srcLineCap);
        }

    }

    /**
     * Specifies the line end decoration, such as a triangle or arrowhead.
     *
     * @param style the line end decoration style
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineHeadDecoration(DecorationShape style) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.getOrCreateHeadEnd().setType(style == null ? null : LineEndType.valueOf(style.name()));
    }

    /**
     * @return the line end decoration shape
     */
    @SuppressWarnings("WeakerAccess")
    public DecorationShape getLineHeadDecoration() {
        XDDFLineProperties ln = getLn(this, false);
        XDDFLineEndProperties lnEnd = ln == null ? null : ln.getHeadEnd();
        return lnEnd == null || lnEnd.getType() == null
            ? DecorationShape.NONE
            : DecorationShape.fromOoxmlId(lnEnd.getType().toOoxml().intValue());
    }

    /**
     * specifies decoration width of the head of a line.
     *
     * @param style the decoration width
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineHeadWidth(DecorationSize style) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.getOrCreateHeadEnd().setWidth(style == null ? null : LineEndWidth.valueOf(style.name()));
    }

    /**
     * @return the line end decoration width
     */
    @SuppressWarnings("WeakerAccess")
    public DecorationSize getLineHeadWidth() {
        XDDFLineProperties ln = getLn(this, false);
        XDDFLineEndProperties lnEnd = ln == null ? null : ln.getHeadEnd();
        return lnEnd == null || lnEnd.getWidth() == null
            ? DecorationSize.MEDIUM
            : DecorationSize.fromOoxmlId(lnEnd.getWidth().toOoxml().intValue());
    }

    /**
     * Specifies the line end width in relation to the line width.
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineHeadLength(DecorationSize style) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.getOrCreateHeadEnd().setLength(style == null ? null : LineEndLength.valueOf(style.name()));
    }

    /**
     * @return the line end decoration length
     */
    @SuppressWarnings("WeakerAccess")
    public DecorationSize getLineHeadLength() {
        XDDFLineProperties ln = getLn(this, false);
        XDDFLineEndProperties lnEnd = ln == null ? null : ln.getHeadEnd();
        return lnEnd == null || lnEnd.getLength() == null
            ? DecorationSize.MEDIUM
            : DecorationSize.fromOoxmlId(lnEnd.getLength().toOoxml().intValue());
    }

    /**
     * Specifies the line end decoration, such as a triangle or arrowhead.
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineTailDecoration(DecorationShape style) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.getOrCreateTailEnd().setType(style == null ? null : LineEndType.valueOf(style.name()));
    }

    /**
     * @return the line end decoration shape
     */
    @SuppressWarnings("WeakerAccess")
    public DecorationShape getLineTailDecoration() {
        XDDFLineProperties ln = getLn(this, false);
        XDDFLineEndProperties lnEnd = ln == null ? null : ln.getTailEnd();
        return lnEnd == null || lnEnd.getType() == null
            ? DecorationShape.NONE
            : DecorationShape.fromOoxmlId(lnEnd.getType().toOoxml().intValue());
    }

    /**
     * specifies decorations which can be added to the tail of a line.
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineTailWidth(DecorationSize style) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.getOrCreateTailEnd().setWidth(style == null ? null : LineEndWidth.valueOf(style.name()));
    }

    /**
     * @return the line end decoration width
     */
    @SuppressWarnings("WeakerAccess")
    public DecorationSize getLineTailWidth() {
        XDDFLineProperties ln = getLn(this, false);
        XDDFLineEndProperties lnEnd = ln == null ? null : ln.getTailEnd();
        return lnEnd == null || lnEnd.getWidth() == null
            ? DecorationSize.MEDIUM
            : DecorationSize.fromOoxmlId(lnEnd.getWidth().toOoxml().intValue());
    }

    /**
     * Specifies the line end width in relation to the line width.
     */
    @SuppressWarnings("WeakerAccess")
    public void setLineTailLength(DecorationSize style) {
        XDDFLineProperties ln = getLn(this, true);
        if (ln == null) {
            return;
        }
        ln.getOrCreateTailEnd().setLength(style == null ? null : LineEndLength.valueOf(style.name()));
    }

    /**
     * @return the line end decoration length
     */
    @SuppressWarnings("WeakerAccess")
    public DecorationSize getLineTailLength() {
        XDDFLineProperties ln = getLn(this, false);
        XDDFLineEndProperties lnEnd = ln == null ? null : ln.getTailEnd();
        return lnEnd == null || lnEnd.getLength() == null
            ? DecorationSize.MEDIUM
            : DecorationSize.fromOoxmlId(lnEnd.getLength().toOoxml().intValue());
    }

    @Override
    public Guide getAdjustValue(String name) {
        XSLFGeometryProperties gp = XSLFPropertiesDelegate.getGeometryDelegate(getShapeProperties());

        XDDFPresetGeometry2D presetGeom = gp == null ? null : gp.getPresetGeometry();
        if (presetGeom != null) {
            for (XDDFGeometryGuide g : presetGeom.getAdjustValues()) {
                if (g.getName().equals(name)) {
                    Guide gd = new Guide();
                    gd.setName(g.getName());
                    gd.setFmla(g.getFormula());
                    return gd;
                }
            }
        }

        return null;
    }

    @Override
    public LineDecoration getLineDecoration() {
        return new LineDecoration() {
            @Override
            public DecorationShape getHeadShape() {
                return getLineHeadDecoration();
            }

            @Override
            public DecorationSize getHeadWidth() {
                return getLineHeadWidth();
            }

            @Override
            public DecorationSize getHeadLength() {
                return getLineHeadLength();
            }

            @Override
            public DecorationShape getTailShape() {
                return getLineTailDecoration();
            }

            @Override
            public DecorationSize getTailWidth() {
                return getLineTailWidth();
            }

            @Override
            public DecorationSize getTailLength() {
                return getLineTailLength();
            }
        };
    }

    /**
     * fetch shape fill as a java.awt.Paint
     *
     * @return either Color or GradientPaint or TexturePaint or null
     */
    @Override
    public FillStyle getFillStyle() {
        return XSLFSimpleShape.this::getFillPaint;
    }

    @Override
    public StrokeStyle getStrokeStyle() {
        return new StrokeStyle() {
            @Override
            public PaintStyle getPaint() {
                return XSLFSimpleShape.this.getLinePaint();
            }

            @Override
            public LineCap getLineCap() {
                return XSLFSimpleShape.this.getLineCap();
            }

            @Override
            public LineDash getLineDash() {
                return XSLFSimpleShape.this.getLineDash();
            }

            @Override
            public double getLineWidth() {
                return XSLFSimpleShape.this.getLineWidth();
            }

            @Override
            public LineCompound getLineCompound() {
                return XSLFSimpleShape.this.getLineCompound();
            }

        };
    }

    @Override
    public void setStrokeStyle(Object... styles) {
        if (styles.length == 0) {
            // remove stroke
            setLineColor(null);
            return;
        }

        // TODO: handle PaintStyle
        for (Object st : styles) {
            if (st instanceof Number number) {
                setLineWidth(number.doubleValue());
            } else if (st instanceof LineCap cap) {
                setLineCap(cap);
            } else if (st instanceof LineDash dash) {
                setLineDash(dash);
            } else if (st instanceof LineCompound compound) {
                setLineCompound(compound);
            } else if (st instanceof Color color) {
                setLineColor(color);
            }
        }
    }

    @Override
    public XSLFHyperlink getHyperlink() {
        var cNvPr = getCNvPr();
        if (cNvPr == null || !cNvPr.isSetHlinkClick()) {
            return null;
        }
        return new XSLFHyperlink(cNvPr.getHlinkClick(), getSheet());
    }

    @Override
    public XSLFHyperlink createHyperlink() {
        XSLFHyperlink hl = getHyperlink();
        if (hl == null) {
            var cNvPr = getCNvPr();
            hl = new XSLFHyperlink(cNvPr.addNewHlinkClick(), getSheet());
        }
        return hl;
    }

    private static XDDFLineProperties getLn(XSLFShape shape, boolean create) {
        XDDFShapeProperties pr = shape.getDrawingShapeProperties();
        if (pr == null) {
            LOG.atWarn().log("{} doesn't have line properties", shape.getClass());
            return null;
        }
        return create ? pr.getOrCreateLineProperties() : pr.getLineProperties();
    }
}
