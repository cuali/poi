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

import org.apache.poi.sl.draw.DrawPaint;
import org.apache.poi.sl.usermodel.ColorStyle;
import org.apache.poi.sl.usermodel.PaintStyle;
import org.apache.poi.sl.usermodel.PaintStyle.SolidPaint;
import org.apache.poi.sl.usermodel.StrokeStyle;
import org.apache.poi.sl.usermodel.StrokeStyle.LineCap;
import org.apache.poi.sl.usermodel.StrokeStyle.LineCompound;
import org.apache.poi.sl.usermodel.StrokeStyle.LineDash;
import org.apache.poi.sl.usermodel.TableCell;
import org.apache.poi.sl.usermodel.VerticalAlignment;
import org.apache.poi.util.Removal;
import org.apache.poi.util.Units;
import org.apache.poi.xddf.usermodel.CompoundLine;
import org.apache.poi.xddf.usermodel.LineEndLength;
import org.apache.poi.xddf.usermodel.LineEndType;
import org.apache.poi.xddf.usermodel.LineEndWidth;
import org.apache.poi.xddf.usermodel.OnOffStyleType;
import org.apache.poi.xddf.usermodel.PenAlignment;
import org.apache.poi.xddf.usermodel.PresetLineDash;
import org.apache.poi.xddf.usermodel.XDDFColor;
import org.apache.poi.xddf.usermodel.XDDFColorSchemeBased;
import org.apache.poi.xddf.usermodel.XDDFFillProperties;
import org.apache.poi.xddf.usermodel.XDDFFontReference;
import org.apache.poi.xddf.usermodel.XDDFGradientFillProperties;
import org.apache.poi.xddf.usermodel.XDDFLineProperties;
import org.apache.poi.xddf.usermodel.XDDFNoFillProperties;
import org.apache.poi.xddf.usermodel.XDDFPatternFillProperties;
import org.apache.poi.xddf.usermodel.XDDFPoint2D;
import org.apache.poi.xddf.usermodel.XDDFPositiveSize2D;
import org.apache.poi.xddf.usermodel.XDDFPresetLineDash;
import org.apache.poi.xddf.usermodel.XDDFSolidFillProperties;
import org.apache.poi.xddf.usermodel.XDDFTableCell;
import org.apache.poi.xddf.usermodel.XDDFTableCellBorderStyle;
import org.apache.poi.xddf.usermodel.XDDFLineStyleList;
import org.apache.poi.xddf.usermodel.XDDFStyleMatrix;
import org.apache.poi.xddf.usermodel.XDDFStyleMatrixReference;
import org.apache.poi.xddf.usermodel.XDDFThemeableLineStyle;
import org.apache.poi.xddf.usermodel.XDDFTableCellProperties;
import org.apache.poi.xddf.usermodel.XDDFTablePartStyle;
import org.apache.poi.xddf.usermodel.XDDFTableProperties;
import org.apache.poi.xddf.usermodel.XDDFTableStyle;
import org.apache.poi.xddf.usermodel.XDDFTableStyleCellStyle;
import org.apache.poi.xddf.usermodel.XDDFTableStyleTextStyle;
import org.apache.poi.xddf.usermodel.XDDFTransform2D;
import org.apache.poi.xddf.usermodel.text.AnchorType;
import org.apache.poi.xddf.usermodel.text.TextVerticalType;
import org.apache.poi.xddf.usermodel.text.XDDFRunProperties;
import org.apache.poi.xddf.usermodel.text.XDDFTextBody;
import org.apache.poi.xslf.usermodel.XSLFPropertiesDelegate.XSLFFillProperties;
import org.apache.poi.xslf.usermodel.XSLFTableStyle.TablePartStyle;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.drawingml.x2006.main.CTRegularTextRun;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTableCellProperties;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextBody;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextField;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextLineBreak;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTextParagraph;
import org.openxmlformats.schemas.drawingml.x2006.main.CTTransform2D;

/**
 * Represents a cell of a table in a .pptx presentation
 * <p>
 * PowerPoint draws an edge shared by two cells from the bottom or right border of the upper or left cell,
 * even if that border is unset or has no fill, and it ignores the borders of merged-away cells.
 * So setting or removing a border also updates the other cell sharing that edge. For a merged-away cell,
 * it also updates the first cell of the merged range and all the neighbours along the merged range.
 * If two cells set the same shared edge, the last call wins.
 * Merging cells does not update existing borders, so merge the cells before setting their borders.
 */
public class XSLFTableCell extends XSLFTextShape implements TableCell<XSLFShape, XSLFTextParagraph> {
    private final XDDFTableCell cell;
    private XDDFTableCellProperties _tcPr;
    private final XSLFTable table;
    private int row, col;

    /**
     * Volatile/temporary anchor - e.g. for rendering
     */
    private Rectangle2D anchor;

    /* package */ XSLFTableCell(XDDFTableCell cell, XSLFTable table) {
        super(cell.getXmlObject(), table.getSheet());
        this.cell = cell;
        this.table = table;
    }

    @Override
    protected CTTextBody getTextBody(boolean create) {
        XDDFTableCell cell = getCell();
        XDDFTextBody body = create ? cell.getOrCreateTextBody(this) : cell.getTextBody();
        return body == null ? null : body.getXmlObject();
    }

    static XDDFTableCell prototype() {
        XDDFTableCell cell = XDDFTableCell.newInstance();
        XDDFTableCellProperties pr = cell.getOrCreateProperties();
        pr.getOrCreateLeftLineProperties().setFillProperties(new XDDFNoFillProperties());
        pr.getOrCreateRightLineProperties().setFillProperties(new XDDFNoFillProperties());
        pr.getOrCreateTopLineProperties().setFillProperties(new XDDFNoFillProperties());
        pr.getOrCreateBottomLineProperties().setFillProperties(new XDDFNoFillProperties());
        return cell;
    }

    /**
     * @deprecated use {@link #getDrawingCellProperties(boolean)} instead
     */
    @Deprecated
    @Removal(version = "8.0.0")
    @SuppressWarnings("WeakerAccess")
    protected CTTableCellProperties getCellProperties(boolean create) {
        XDDFTableCellProperties props = getDrawingCellProperties(create);
        return props == null ? null : props.getXmlObject();
    }

    /**
     * @since 6.1.0
     */
    @SuppressWarnings("WeakerAccess")
    protected XDDFTableCellProperties getDrawingCellProperties(boolean create) {
        if (_tcPr == null) {
            XDDFTableCell cell = getCell();
            _tcPr = cell.getProperties();
            if (_tcPr == null && create) {
                _tcPr = cell.getOrCreateProperties();
            }
        }
        return _tcPr;
    }

    @Override
    public void setLeftInset(double margin) {
        getDrawingCellProperties(true).setLeftMargin(Units.toEMU(margin));
    }

    @Override
    public void setRightInset(double margin) {
        getDrawingCellProperties(true).setRightMargin(Units.toEMU(margin));
    }

    @Override
    public void setTopInset(double margin) {
        getDrawingCellProperties(true).setTopMargin(Units.toEMU(margin));
    }

    @Override
    public void setBottomInset(double margin) {
        getDrawingCellProperties(true).setBottomMargin(Units.toEMU(margin));
    }

    // The insets of a table cell are stored in the tcPr margins of this cell,
    // not in the bodyPr of the text body, which is read by the inherited getters.
    // The defaults are 0.1 inches for the horizontal and 0.05 inches for the
    // vertical margins.

    @Override
    public double getLeftInset() {
        XDDFTableCellProperties pr = getDrawingCellProperties(false);
        Long margin = pr == null ? null : pr.getLeftMargin();
        return margin == null ? 7.2 : Units.toPoints(margin);
    }

    @Override
    public double getRightInset() {
        XDDFTableCellProperties pr = getDrawingCellProperties(false);
        Long margin = pr == null ? null : pr.getRightMargin();
        return margin == null ? 7.2 : Units.toPoints(margin);
    }

    @Override
    public double getTopInset() {
        XDDFTableCellProperties pr = getDrawingCellProperties(false);
        Long margin = pr == null ? null : pr.getTopMargin();
        return margin == null ? 3.6 : Units.toPoints(margin);
    }

    @Override
    public double getBottomInset() {
        XDDFTableCellProperties pr = getDrawingCellProperties(false);
        Long margin = pr == null ? null : pr.getBottomMargin();
        return margin == null ? 3.6 : Units.toPoints(margin);
    }

    private XDDFLineProperties getLine(BorderEdge edge, boolean create) {
        if (edge == null) {
            throw new IllegalArgumentException("BorderEdge needs to be specified.");
        }

        XDDFTableCellProperties pr = getDrawingCellProperties(create);
        if (pr == null) {
            return null;
        }

        XDDFTableCellProperties.Edge xEdge = toEdge(edge);
        return create ? pr.getOrCreateLineProperties(xEdge) : pr.getLineProperties(xEdge);
    }

    /**
     * Returns the effective border line: the direct line of this cell or, if unset
     * or an explicit noFill (the default of new cells), the line defined by the table style.
     */
    private XDDFLineProperties getEffectiveLine(BorderEdge edge) {
        XDDFLineProperties own = getLine(edge, false);
        if (own != null && !(own.getFillProperties() instanceof XDDFNoFillProperties)) {
            return own;
        }
        XDDFLineProperties style = getStyleLine(edge);
        return style != null ? style : own;
    }

    /**
     * Resolves the border line of this cell from the table style, applying the
     * theme's line style referenced by the table style.
     */
    private XDDFLineProperties getStyleLine(BorderEdge edge) {
        XDDFTablePartStyle tps = getTablePartStyle(null);
        XDDFTableStyleCellStyle tcStyle = tps == null ? null : tps.getCellStyle();
        XDDFTableCellBorderStyle tcBdr = tcStyle == null ? null : tcStyle.getCellBorders();
        if (tcBdr == null) {
            return null;
        }

        final int rowCount = table.getNumberOfRows();
        final int colCount = table.getNumberOfColumns();
        XDDFTableCellBorderStyle.Edge xEdge = switch (edge) {
            case left -> col > 0 ? XDDFTableCellBorderStyle.Edge.insideV : XDDFTableCellBorderStyle.Edge.left;
            case right -> col < colCount - 1 ? XDDFTableCellBorderStyle.Edge.insideV : XDDFTableCellBorderStyle.Edge.right;
            case top -> row > 0 ? XDDFTableCellBorderStyle.Edge.insideH : XDDFTableCellBorderStyle.Edge.top;
            case bottom -> row < rowCount - 1 ? XDDFTableCellBorderStyle.Edge.insideH : XDDFTableCellBorderStyle.Edge.bottom;
        };

        XDDFThemeableLineStyle tls = tcBdr.getEdge(xEdge);
        if (tls == null) {
            return null;
        }
        XDDFLineProperties line = tls.getLineProperties();
        if (line != null) {
            return line;
        }
        XDDFStyleMatrixReference ref = tls.getLineReference();
        if (ref == null) {
            return null;
        }

        XDDFStyleMatrix formatScheme = getSheet().getTheme().getDrawingTheme()
            .getThemeElements().getFormatScheme();
        XDDFLineStyleList lineStyles = formatScheme == null ? null : formatScheme.getLineStyleList();
        int idx = (int) ref.getIndex() - 1;
        XDDFLineProperties themeLine = lineStyles == null || idx < 0 || lineStyles.size() <= idx
            ? null
            : lineStyles.getLine(idx);
        if (themeLine == null) {
            return null;
        }

        // the theme line is shared, operate on a copy
        XDDFLineProperties resolved = themeLine.copy();
        XDDFColor refColor = ref.getColor();
        if (refColor != null) {
            resolved.setFillProperties(new XDDFSolidFillProperties(refColor));
        }
        return resolved;
    }

    private static XDDFTableCellProperties.Edge toEdge(BorderEdge edge) {
        return switch (edge) {
            case bottom -> XDDFTableCellProperties.Edge.BOTTOM;
            case left -> XDDFTableCellProperties.Edge.LEFT;
            case top -> XDDFTableCellProperties.Edge.TOP;
            case right -> XDDFTableCellProperties.Edge.RIGHT;
        };
    }

    public XDDFLineProperties getBorderProperties(BorderEdge edge) {
        return getLine(edge, false);
    }

    public void setBorderProperties(BorderEdge edge, XDDFLineProperties properties) {
        XDDFLineProperties line = getLine(edge, true);
        if (line != null) {
            line.getXmlObject().set(properties.getXmlObject().copy());
            syncBorder(edge);
        }
    }

    /**
     * Copies a border to the cells which share its edge
     */
    private void syncBorder(BorderEdge edge) {
        table.getDrawingTable().syncBorder(row, col, toEdge(edge));
    }

    @Override
    public void removeBorder(BorderEdge edge) {
        table.getDrawingTable().removeBorder(row, col, toEdge(edge));
    }

    @Override
    public StrokeStyle getBorderStyle(final BorderEdge edge) {
        final Double width = getBorderWidth(edge);
        return (width == null) ? null : new StrokeStyle() {
            @Override
            public PaintStyle getPaint() {
                return DrawPaint.createSolidPaint(getBorderColor(edge));
            }

            @Override
            public LineCap getLineCap() {
                return getBorderCap(edge);
            }

            @Override
            public LineDash getLineDash() {
                return getBorderDash(edge);
            }

            @Override
            public LineCompound getLineCompound() {
                return getBorderCompound(edge);
            }

            @Override
            public double getLineWidth() {
                return width;
            }
        };
    }

    @Override
    public void setBorderStyle(BorderEdge edge, StrokeStyle style) {
        if (style == null) {
            throw new IllegalArgumentException("StrokeStyle needs to be specified.");
        }

        LineCap cap = style.getLineCap();
        if (cap != null) {
            setBorderCap(edge, cap);
        }

        LineCompound compound = style.getLineCompound();
        if (compound != null) {
            setBorderCompound(edge, compound);
        }

        LineDash dash = style.getLineDash();
        if (dash != null) {
            setBorderDash(edge, dash);
        }

        double width = style.getLineWidth();
        setBorderWidth(edge, width);
    }

    @SuppressWarnings("WeakerAccess")
    public Double getBorderWidth(BorderEdge edge) {
        XDDFLineProperties ln = getEffectiveLine(edge);
        return ln == null ? null : ln.getWidth();
    }

    @Override
    public void setBorderWidth(BorderEdge edge, double width) {
        final XDDFLineProperties ln = getLine(edge, true);
        if (ln == null) {
            return;
        }
        ln.setWidth(width);
        syncBorder(edge);
    }

    private XDDFLineProperties setBorderDefaults(BorderEdge edge) {
        final XDDFLineProperties ln = getLine(edge, true);
        if (ln == null) {
            throw new IllegalStateException("XDDFLineProperties couldn't be initialized");
        }
        ln.setDefaults();
        return ln;
    }

    @Override
    public void setBorderColor(BorderEdge edge, Color color) {
        if (color == null) {
            throw new IllegalArgumentException("Colors need to be specified.");
        }

        final XDDFLineProperties ln = setBorderDefaults(edge);
        ln.setFillProperties(new XDDFSolidFillProperties());
        // XmlBeans copies the fill into the document, so operate on the attached copy
        XDDFSolidFillProperties fill = (XDDFSolidFillProperties) ln.getFillProperties();
        XDDFColor fillColor = fill.getColor();
        var phClr = fillColor instanceof XDDFColorSchemeBased scheme ? scheme.getSchemeColor() : null;
        XSLFColor c = new XSLFColor(fill.getXmlObject(), getSheet().getTheme(), phClr, getSheet());
        c.setColor(color);
        syncBorder(edge);
    }

    @SuppressWarnings("WeakerAccess")
    public Color getBorderColor(BorderEdge edge) {
        XDDFLineProperties ln = getEffectiveLine(edge);
        if (ln == null || !(ln.getFillProperties() instanceof XDDFSolidFillProperties fill)) {
            return null;
        }

        XDDFColor fillColor = fill.getColor();
        var phClr = fillColor instanceof XDDFColorSchemeBased scheme ? scheme.getSchemeColor() : null;
        XSLFColor c = new XSLFColor(fill.getXmlObject(), getSheet().getTheme(), phClr, getSheet());
        return c.getColor();
    }

    @SuppressWarnings("WeakerAccess")
    public LineCompound getBorderCompound(BorderEdge edge) {
        XDDFLineProperties ln = getEffectiveLine(edge);
        if (ln == null || !(ln.getFillProperties() instanceof XDDFSolidFillProperties)
                || ln.getCompoundLine() == null) {
            return null;
        }

        return LineCompound.fromOoxmlId(ln.getCompoundLine().toOoxml().intValue());
    }

    @Override
    public void setBorderCompound(BorderEdge edge, LineCompound compound) {
        if (compound == null) {
            throw new IllegalArgumentException("LineCompound need to be specified.");
        }

        XDDFLineProperties ln = setBorderDefaults(edge);
        ln.setCompoundLine(CompoundLine.valueOf(compound.name()));
        syncBorder(edge);
    }

    @SuppressWarnings("WeakerAccess")
    public LineDash getBorderDash(BorderEdge edge) {
        XDDFLineProperties ln = getEffectiveLine(edge);
        if (ln == null || !(ln.getFillProperties() instanceof XDDFSolidFillProperties)
                || ln.getPresetDash() == null) {
            return null;
        }

        return LineDash.fromOoxmlId(ln.getPresetDash().getValue().toOoxml().intValue());
    }

    @Override
    public void setBorderDash(BorderEdge edge, LineDash dash) {
        if (dash == null) {
            throw new IllegalArgumentException("LineDash need to be specified.");
        }

        XDDFLineProperties ln = setBorderDefaults(edge);
        ln.setPresetDash(new XDDFPresetLineDash(PresetLineDash.fromOoxmlId(dash.ooxmlId)));
        syncBorder(edge);
    }

    @SuppressWarnings("WeakerAccess")
    public LineCap getBorderCap(BorderEdge edge) {
        XDDFLineProperties ln = getEffectiveLine(edge);
        if (ln == null || !(ln.getFillProperties() instanceof XDDFSolidFillProperties)
                || ln.getLineCap() == null) {
            return null;
        }

        return LineCap.fromOoxmlId(ln.getLineCap().toOoxml().intValue());
    }

    @SuppressWarnings("WeakerAccess")
    public void setBorderCap(BorderEdge edge, LineCap cap) {
        if (cap == null) {
            throw new IllegalArgumentException("LineCap need to be specified.");
        }

        XDDFLineProperties ln = setBorderDefaults(edge);
        ln.setLineCap(org.apache.poi.xddf.usermodel.LineCap.valueOf(cap.name()));
        syncBorder(edge);
    }

    /**
     * Specifies a solid color fill. The shape is filled entirely with the
     * specified color.
     *
     * @param color
     *            the solid color fill. The value of <code>null</code> unsets
     *            the solidFIll attribute from the underlying xml
     */
    @Override
    public void setFillColor(Color color) {
        XDDFTableCellProperties spPr = getDrawingCellProperties(true);
        if (color == null) {
            if (spPr.getFillProperties() instanceof XDDFSolidFillProperties) {
                spPr.setFillProperties(null);
            }
            return;
        }

        XDDFSolidFillProperties fill;
        if (spPr.getFillProperties() instanceof XDDFSolidFillProperties solid) {
            fill = solid;
        } else {
            spPr.setFillProperties(new XDDFSolidFillProperties());
            // XmlBeans copies the fill into the document, so operate on the attached
            // copy instead of the detached original
            fill = (XDDFSolidFillProperties) spPr.getFillProperties();
        }
        XDDFColor fillColor = fill.getColor();
        var phClr = fillColor instanceof XDDFColorSchemeBased scheme ? scheme.getSchemeColor() : null;
        XSLFColor c = new XSLFColor(fill.getXmlObject(), getSheet().getTheme(), phClr, getSheet());
        c.setColor(color);
    }

    /**
     *
     * @return solid fill color of null if not set
     */
    @Override
    public Color getFillColor() {
        PaintStyle ps = getFillPaint();
        if (ps instanceof SolidPaint) {
            ColorStyle cs = ((SolidPaint) ps).getSolidColor();
            return DrawPaint.applyColorTransform(cs);
        }

        return null;
    }

    @SuppressWarnings("resource")
    @Override
    public PaintStyle getFillPaint() {
        XSLFSheet sheet = getSheet();
        XSLFTheme theme = sheet.getTheme();
        final boolean hasPlaceholder = getPlaceholder() != null;
        XmlObject props = getCellProperties(false);
        XSLFFillProperties fp = XSLFPropertiesDelegate.getFillDelegate(props);
        if (fp != null) {
            PaintStyle paint = selectPaint(fp, null, sheet.getPackagePart(), theme, hasPlaceholder);
            if (paint != null) {
                return paint;
            }
        }

        XDDFTablePartStyle tps = getTablePartStyle(null);
        XDDFTableStyleCellStyle tcStyle = tps == null ? null : tps.getCellStyle();
        if (tcStyle == null || (!tcStyle.isSetFill() && !tcStyle.isSetFillReference())) {
            tps = getTablePartStyle(TablePartStyle.wholeTbl);
            tcStyle = tps == null ? null : tps.getCellStyle();
            if (tcStyle == null) {
                return null;
            }
        }

        XMLSlideShow slideShow = sheet.getSlideShow();
        // the properties delegate works on raw xml beans, so unwrap at this boundary
        if (tcStyle.isSetFill()) {
            props = tcStyle.getXmlObject().getFill();
        } else if (tcStyle.isSetFillReference()) {
            props = tcStyle.getXmlObject().getFillRef();
        } else {
            return null;
        }

        fp = XSLFPropertiesDelegate.getFillDelegate(props);
        if (fp != null) {
            PaintStyle paint = selectPaint(fp, null, slideShow.getPackagePart(), theme, hasPlaceholder);
            if (paint != null) {
                return paint;
            }
        }

        return null;
    }

    /**
     * Retrieves the part style depending on the location of this cell
     *
     * @param tablePartStyle
     *            the part to be returned, usually this is null and only set
     *            when used as a helper method
     * @return the table part style
     */
    private XDDFTablePartStyle getTablePartStyle(TablePartStyle tablePartStyle) {
        XSLFTableStyle tabStyle = table.getTableStyle();
        if (tabStyle == null) {
            return null;
        }
        XDDFTableStyle.TablePart override = tablePartStyle == null
            ? null
            : XDDFTableStyle.TablePart.valueOf(tablePartStyle.name());
        return table.getDrawingTable().getPartStyle(row, col, override, tabStyle.getDrawingTableStyle());
    }

    void setGridSpan(int gridSpan_) {
        getCell().setGridSpan(gridSpan_);
    }

    @Override
    public int getGridSpan() {
        return getCell().getGridSpan();
    }

    void setRowSpan(int rowSpan_) {
        getCell().setRowSpan(rowSpan_);
    }

    @Override
    public int getRowSpan() {
        return getCell().getRowSpan();
    }

    void setHMerge() {
        getCell().setHMerge(true);
    }

    void setVMerge() {
        getCell().setVMerge(true);
    }

    @Override
    public void setVerticalAlignment(VerticalAlignment anchor) {
        XDDFTableCellProperties cellProps = getDrawingCellProperties(true);
        if (anchor == null) {
            cellProps.setAnchor(null);
        } else {
            cellProps.setAnchor(switch (anchor) {
                case TOP -> AnchorType.TOP;
                case MIDDLE -> AnchorType.CENTER;
                case BOTTOM -> AnchorType.BOTTOM;
                case JUSTIFIED -> AnchorType.JUSTIFIED;
                case DISTRIBUTED -> AnchorType.DISTRIBUTED;
            });
        }
    }

    @Override
    public VerticalAlignment getVerticalAlignment() {
        XDDFTableCellProperties cellProps = getDrawingCellProperties(false);

        VerticalAlignment align = VerticalAlignment.TOP;
        if (cellProps != null && cellProps.getAnchor() != null) {
            align = switch (cellProps.getAnchor()) {
                case TOP -> VerticalAlignment.TOP;
                case CENTER -> VerticalAlignment.MIDDLE;
                case BOTTOM -> VerticalAlignment.BOTTOM;
                case JUSTIFIED -> VerticalAlignment.JUSTIFIED;
                case DISTRIBUTED -> VerticalAlignment.DISTRIBUTED;
            };
        }
        return align;
    }

    /**
     * @since 3.15-beta2
     */
    @Override
    public void setTextDirection(TextDirection orientation) {
        XDDFTableCellProperties cellProps = getDrawingCellProperties(true);
        if (orientation == null) {
            cellProps.setTextDirection(null);
        } else {
            cellProps.setTextDirection(switch (orientation) {
                case VERTICAL -> TextVerticalType.VERTICAL;
                case VERTICAL_270 -> TextVerticalType.VERTICAL_270;
                case STACKED -> TextVerticalType.WORD_ART_VERTICAL;
                default -> TextVerticalType.HORIZONTAL;
            });
        }
    }

    /**
     * @since 3.15-beta2
     */
    @Override
    public TextDirection getTextDirection() {
        XDDFTableCellProperties cellProps = getDrawingCellProperties(false);

        TextVerticalType orientation;
        if (cellProps != null && cellProps.getTextDirection() != null) {
            orientation = cellProps.getTextDirection();
        } else {
            orientation = TextVerticalType.HORIZONTAL;
        }

        return switch (orientation) {
            case VERTICAL, EAST_ASIAN_VERTICAL, MONGOLIAN_VERTICAL ->
                    TextDirection.VERTICAL;
            case VERTICAL_270 -> TextDirection.VERTICAL_270;
            case WORD_ART_VERTICAL, WORD_ART_VERTICAL_RTL ->
                    TextDirection.STACKED;
            default -> TextDirection.HORIZONTAL;
        };
    }

    private XDDFTableCell getCell() {
        return cell != null ? cell : XDDFTableCell.of(getXmlObject());
    }

    /* package */ void setRowColIndex(int row, int col) {
        this.row = row;
        this.col = col;
    }

    /**
     * Return a fake-xfrm which is used for calculating the text height
     */
    protected CTTransform2D getXfrm() {
        Rectangle2D anc = getAnchor();
        CTTransform2D xfrm = CTTransform2D.Factory.newInstance();
        XDDFTransform2D xfrm2d = XDDFTransform2D.of(xfrm);
        xfrm2d.setOffset(new XDDFPoint2D(Units.toEMU(anc.getX()), Units.toEMU(anc.getY())));
        xfrm2d.setExtension(new XDDFPositiveSize2D(Units.toEMU(anc.getWidth()), Units.toEMU(anc.getHeight())));
        return xfrm;
    }

    /**
     * There's no real anchor for table cells - this method is used to
     * temporarily store the location of the cell for a later retrieval, e.g.
     * for rendering
     *
     * @since 3.15-beta2
     */
    @Override
    public void setAnchor(Rectangle2D anchor) {
        if (this.anchor == null) {
            this.anchor = (Rectangle2D) anchor.clone();
        } else {
            this.anchor.setRect(anchor);
        }
    }

    /**
     * @since 3.15-beta2
     */
    @Override
    public Rectangle2D getAnchor() {
        if (anchor == null) {
            table.updateCellAnchor();
        }
        // anchor should be set, after updateCellAnchor is through
        assert (anchor != null);
        return anchor;
    }

    /**
     * @since 3.15-beta2
     */
    @Override
    public boolean isMerged() {
        return getCell().isHMerge() || getCell().isVMerge();
    }

    /**
     * @since 3.15-beta2
     */
    @Override
    protected XSLFCellTextParagraph newTextParagraph(CTTextParagraph p) {
        return new XSLFCellTextParagraph(p, this);
    }

    @Override
    protected XmlObject getShapeProperties() {
        return getCellProperties(false);
    }

    /**
     * @since 3.15-beta2
     */
    private final class XSLFCellTextParagraph extends XSLFTextParagraph {
        private XSLFCellTextParagraph(CTTextParagraph p, XSLFTextShape shape) {
            super(p, shape);
        }

        @Override
        protected XSLFCellTextRun newTextRun(CTRegularTextRun r) {
            return new XSLFCellTextRun(r, this);
        }
        
        @Override
        protected XSLFCellTextRun newTextRun(CTTextField r) {
            return new XSLFCellTextRun(r, this);
        }
        
        @Override
        protected XSLFCellTextRun newTextRun(CTTextLineBreak r) {
            return new XSLFCellTextRun(r, this);
        }
    }

    /**
     * @since 3.15-beta2
     */
    private final class XSLFCellTextRun extends XSLFTextRun {
        private XSLFCellTextRun(CTRegularTextRun r, XSLFTextParagraph p) {
            super(r, p);
        }
        
        private XSLFCellTextRun(CTTextField r, XSLFTextParagraph p) {
            super(r, p);
        }
        
        private XSLFCellTextRun(CTTextLineBreak r, XSLFTextParagraph p) {
            super(r, p);
        }

        @Override
        public PaintStyle getFontColor() {
            XDDFTableStyleTextStyle txStyle = getTextStyle();
            if (txStyle == null || txStyle.getColor() == null) {
                txStyle = getFallbackTextStyle();
            }
            if (txStyle == null) {
                // No table styling, so just use the text run output
                return super.getFontColor();
            } else {
                final XDDFRunProperties ownProps = getOwnRunProperties();
                final XDDFFillProperties fill = ownProps == null ? null : ownProps.getFillProperties();
                if (fill instanceof XDDFSolidFillProperties
                        || fill instanceof XDDFGradientFillProperties
                        || fill instanceof XDDFPatternFillProperties) {
                    // If this run has style set locally, then it overrides table cell style.
                    return super.getFontColor();
                } else {
                    // Otherwise just use the properties from the table cell style.
                    XDDFFontReference fontRef = txStyle.getFontReference();
                    XDDFColor fontColor = fontRef == null ? null : fontRef.getColor();
                    var phClr = fontColor instanceof XDDFColorSchemeBased scheme ? scheme.getSchemeColor() : null;

                    XSLFTheme theme = getSheet().getTheme();
                    try {
                        final XSLFColor c = new XSLFColor(txStyle.getXmlObject(), theme, phClr, getSheet());
                        return DrawPaint.createSolidPaint(c.getColorStyle());
                    } catch (IllegalArgumentException e) {
                        return super.getFontColor();
                    }
                }
            }
        }

        @Override
        public boolean isBold() {
            XDDFTableStyleTextStyle txStyle = getTextStyle();
            if (txStyle == null) {
                // No table styling, so just use the text run output
                return super.isBold();
            } else {
                final XDDFRunProperties ownProps = getOwnRunProperties();
                final Boolean ownBold = ownProps == null ? null : ownProps.getBold();
                if (ownBold != null) {
                    // If this run has bold set locally, then it overrides table cell style.
                    return ownBold;
                } else {
                    // Otherwise just use the properties from the table cell style.
                    return txStyle.getBold() == OnOffStyleType.ON;
                }
            }
        }

        @Override
        public boolean isItalic() {
            XDDFTableStyleTextStyle txStyle = getTextStyle();
            if (txStyle == null) {
                // No table styling, so just use the text run output
                return super.isItalic();
            } else {
                final XDDFRunProperties ownProps = getOwnRunProperties();
                final Boolean ownItalic = ownProps == null ? null : ownProps.getItalic();
                if (ownItalic != null) {
                    // If this run has italic set locally, then it overrides table cell style.
                    return ownItalic;
                } else {
                    // Otherwise just use the properties from the table cell style.
                    return txStyle.getItalic() == OnOffStyleType.ON;
                }
            }
        }

        private XDDFTableStyleTextStyle getTextStyle() {
            XDDFTablePartStyle tps = getTablePartStyle(null);
            if (tps == null || tps.getTextStyle() == null) {
                return getFallbackTextStyle();
            }
            return tps.getTextStyle();
        }

        private XDDFTableStyleTextStyle getFallbackTextStyle() {
            XDDFTablePartStyle tps = getTablePartStyle(TablePartStyle.wholeTbl);
            return (tps == null) ? null : tps.getTextStyle();
        }
    }
}
