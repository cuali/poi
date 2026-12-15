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

package org.apache.poi.xslf.usermodel;

import java.awt.geom.Path2D;
import java.util.List;

import org.apache.poi.sl.draw.geom.AdjustPointIf;
import org.apache.poi.sl.draw.geom.AdjustValueIf;
import org.apache.poi.sl.draw.geom.ArcToCommandIf;
import org.apache.poi.sl.draw.geom.ClosePathCommand;
import org.apache.poi.sl.draw.geom.ConnectionSiteIf;
import org.apache.poi.sl.draw.geom.Context;
import org.apache.poi.sl.draw.geom.CurveToCommandIf;
import org.apache.poi.sl.draw.geom.CustomGeometry;
import org.apache.poi.sl.draw.geom.GuideIf;
import org.apache.poi.sl.draw.geom.LineToCommandIf;
import org.apache.poi.sl.draw.geom.MoveToCommandIf;
import org.apache.poi.sl.draw.geom.PathCommand;
import org.apache.poi.sl.draw.geom.PathIf;
import org.apache.poi.sl.draw.geom.QuadToCommandIf;
import org.apache.poi.sl.usermodel.PaintStyle;
import org.apache.poi.util.Beta;
import org.apache.poi.xddf.usermodel.PathFillMode;
import org.apache.poi.xddf.usermodel.XDDFAdjustHandlePolar;
import org.apache.poi.xddf.usermodel.XDDFAdjustHandleXY;
import org.apache.poi.xddf.usermodel.XDDFAdjustPoint2D;
import org.apache.poi.xddf.usermodel.XDDFConnectionSite;
import org.apache.poi.xddf.usermodel.XDDFCustomGeometry2D;
import org.apache.poi.xddf.usermodel.XDDFGeometryGuide;
import org.apache.poi.xddf.usermodel.XDDFGeometryRectangle;
import org.apache.poi.xddf.usermodel.XDDFPath;
import org.apache.poi.xddf.usermodel.XDDFPathCommand;
import org.apache.poi.xslf.draw.geom.XSLFPolarAdjustHandle;
import org.apache.poi.xslf.draw.geom.XSLFXYAdjustHandle;

/**
 * Converts preset geometry definitions into XDDF geometry.
 *
 * @since 6.1.0
 */
@Beta
public final class XSLFGeometryConverter {
    private XSLFGeometryConverter() {
    }

    @SuppressWarnings("deprecation")
    public static CustomGeometry convert(XDDFCustomGeometry2D custGeom) {
        CustomGeometry cg = new CustomGeometry();
        if (custGeom == null) {
            return cg;
        }

        for (XDDFAdjustHandleXY xy : custGeom.getXYAdjustHandles()) {
            cg.addAdjustHandle(new XSLFXYAdjustHandle(xy.getXmlObject()));
        }
        for (XDDFAdjustHandlePolar pol : custGeom.getPolarAdjustHandles()) {
            cg.addAdjustHandle(new XSLFPolarAdjustHandle(pol.getXmlObject()));
        }

        for (XDDFGeometryGuide gg : custGeom.getAdjustValues()) {
            cg.addAdjustGuide(new AdjustValue(gg));
        }

        for (XDDFGeometryGuide gg : custGeom.getGuides()) {
            cg.addGeomGuide(new Guide(gg));
        }

        XDDFGeometryRectangle r = custGeom.getRectangle();
        if (r != null) {
            cg.setTextBounds(r.getLeft(), r.getTop(), r.getRight(), r.getBottom());
        }

        for (XDDFConnectionSite cxn : custGeom.getConnectionSites()) {
            cg.addConnectionSite(new ConnectionSite(cxn));
        }

        for (XDDFPath p : custGeom.getPaths()) {
            cg.addPath(new Path2DAdapter(p));
        }

        return cg;
    }

    private static class Guide implements GuideIf {
        private final XDDFGeometryGuide guide;

        Guide(XDDFGeometryGuide guide) {
            this.guide = guide;
        }

        @Override
        public String getName() {
            return guide.getName();
        }

        @Override
        public void setName(String name) {
            guide.setName(name);
        }

        @Override
        public String getFmla() {
            return guide.getFormula();
        }

        @Override
        public void setFmla(String fmla) {
            guide.setFormula(fmla);
        }
    }

    private static final class AdjustValue extends Guide implements AdjustValueIf {
        AdjustValue(XDDFGeometryGuide guide) {
            super(guide);
        }
    }

    private static final class AdjustPoint implements AdjustPointIf {
        private final XDDFAdjustPoint2D point;

        AdjustPoint(XDDFAdjustPoint2D point) {
            this.point = point;
        }

        @Override
        public String getX() {
            return point.getX();
        }

        @Override
        public void setX(String value) {
            point.setX(value);
        }

        @Override
        public boolean isSetX() {
            return point.isSetX();
        }

        @Override
        public String getY() {
            return point.getY();
        }

        @Override
        public void setY(String value) {
            point.setY(value);
        }

        @Override
        public boolean isSetY() {
            return point.isSetY();
        }
    }

    private static final class ConnectionSite implements ConnectionSiteIf {
        private final XDDFConnectionSite cxn;

        ConnectionSite(XDDFConnectionSite cxn) {
            this.cxn = cxn;
        }

        @Override
        public AdjustPointIf getPos() {
            XDDFAdjustPoint2D pos = cxn.getPosition();
            return pos == null ? null : new AdjustPoint(pos);
        }

        @Override
        public void setPos(AdjustPointIf pos) {
            XDDFAdjustPoint2D xpos = cxn.getOrCreatePosition();
            xpos.setX(pos.getX());
            xpos.setY(pos.getY());
        }

        @Override
        public String getAng() {
            return cxn.getAngle();
        }

        @Override
        public void setAng(String value) {
            cxn.setAngle(value);
        }

        @Override
        public boolean isSetAng() {
            return cxn.getAngle() != null;
        }
    }

    private static final class Path2DAdapter implements PathIf {
        private final XDDFPath path;

        Path2DAdapter(XDDFPath path) {
            this.path = path;
        }

        @Override
        public void addCommand(PathCommand cmd) {
            // not supported
        }

        @Override
        public Path2D.Double getPath(Context ctx) {
            Path2D.Double path2D = new Path2D.Double();
            for (XDDFPathCommand xcmd : path.getCommands()) {
                PathCommand pc = switch (xcmd.getType()) {
                    case ARC_TO -> new ArcTo(xcmd);
                    case CUBIC_BEZIER_TO -> new CurveTo(xcmd);
                    case MOVE_TO -> new MoveTo(xcmd);
                    case LINE_TO -> new LineTo(xcmd);
                    case QUAD_BEZIER_TO -> new QuadTo(xcmd);
                    case CLOSE -> new ClosePathCommand();
                };
                pc.execute(path2D, ctx);
            }
            return path2D;
        }

        @Override
        public boolean isStroked() {
            return path.getXmlObject().getStroke();
        }

        @Override
        public void setStroke(boolean stroke) {
            path.getXmlObject().setStroke(stroke);
        }

        @Override
        public boolean isFilled() {
            return path.getFill() != PathFillMode.NONE;
        }

        @Override
        public PaintStyle.PaintModifier getFill() {
            PathFillMode fill = path.getFill();
            if (fill == null) {
                // the fill attribute defaults to "norm"
                return PaintStyle.PaintModifier.NORM;
            }
            return switch (fill) {
                case NORMAL -> PaintStyle.PaintModifier.NORM;
                case LIGHTEN -> PaintStyle.PaintModifier.LIGHTEN;
                case LIGHTEN_LESS -> PaintStyle.PaintModifier.LIGHTEN_LESS;
                case DARKEN -> PaintStyle.PaintModifier.DARKEN;
                case DARKEN_LESS -> PaintStyle.PaintModifier.DARKEN_LESS;
                default -> PaintStyle.PaintModifier.NONE;
            };
        }

        @Override
        public void setFill(PaintStyle.PaintModifier fill) {
            path.setFill(switch (fill) {
                case NORM -> PathFillMode.NORMAL;
                case LIGHTEN -> PathFillMode.LIGHTEN;
                case LIGHTEN_LESS -> PathFillMode.LIGHTEN_LESS;
                case DARKEN -> PathFillMode.DARKEN;
                case DARKEN_LESS -> PathFillMode.DARKEN_LESS;
                default -> PathFillMode.NONE;
            });
        }

        @Override
        public long getW() {
            return path.getXmlObject().getW();
        }

        @Override
        public void setW(long w) {
            path.getXmlObject().setW(w);
        }

        @Override
        public long getH() {
            return path.getXmlObject().getH();
        }

        @Override
        public void setH(long h) {
            path.getXmlObject().setH(h);
        }

        @Override
        public boolean isExtrusionOk() {
            return path.getXmlObject().getExtrusionOk();
        }

        @Override
        public void setExtrusionOk(boolean extrusionOk) {
            path.getXmlObject().setExtrusionOk(extrusionOk);
        }

        private static XDDFAdjustPoint2D getPoint(XDDFPathCommand command, int index) {
            List<XDDFAdjustPoint2D> points = command.getPoints();
            return index < points.size() ? points.get(index) : null;
        }

        private static final class MoveTo implements MoveToCommandIf {
            private final XDDFPathCommand command;

            private MoveTo(XDDFPathCommand command) {
                this.command = command;
            }

            @Override
            public AdjustPointIf getPt() {
                XDDFAdjustPoint2D pt = getPoint(command, 0);
                return pt == null ? null : new AdjustPoint(pt);
            }

            @Override
            public void setPt(AdjustPointIf pt) {
                XDDFAdjustPoint2D xpt = getPoint(command, 0);
                if (xpt != null) {
                    xpt.setX(pt.getX());
                    xpt.setY(pt.getY());
                }
            }
        }

        private static final class LineTo implements LineToCommandIf {
            private final XDDFPathCommand command;

            private LineTo(XDDFPathCommand command) {
                this.command = command;
            }

            @Override
            public AdjustPointIf getPt() {
                XDDFAdjustPoint2D pt = getPoint(command, 0);
                return pt == null ? null : new AdjustPoint(pt);
            }

            @Override
            public void setPt(AdjustPointIf pt) {
                XDDFAdjustPoint2D xpt = getPoint(command, 0);
                if (xpt != null) {
                    xpt.setX(pt.getX());
                    xpt.setY(pt.getY());
                }
            }
        }

        private static final class QuadTo implements QuadToCommandIf {
            private final XDDFPathCommand command;

            private QuadTo(XDDFPathCommand command) {
                this.command = command;
            }

            @Override
            public AdjustPointIf getPt1() {
                return getAdjustPoint(0);
            }

            @Override
            public void setPt1(AdjustPointIf pt1) {
                setAdjustPoint(0, pt1);
            }

            @Override
            public AdjustPointIf getPt2() {
                return getAdjustPoint(1);
            }

            @Override
            public void setPt2(AdjustPointIf pt2) {
                setAdjustPoint(1, pt2);
            }

            private AdjustPointIf getAdjustPoint(int idx) {
                XDDFAdjustPoint2D pt = getPoint(command, idx);
                return pt == null ? null : new AdjustPoint(pt);
            }

            private void setAdjustPoint(int idx, AdjustPointIf pt) {
                XDDFAdjustPoint2D xpt = getPoint(command, idx);
                if (xpt != null) {
                    xpt.setX(pt.getX());
                    xpt.setY(pt.getY());
                }
            }
        }

        private static final class CurveTo implements CurveToCommandIf {
            private final XDDFPathCommand command;

            private CurveTo(XDDFPathCommand command) {
                this.command = command;
            }

            @Override
            public AdjustPointIf getPt1() {
                return getAdjustPoint(0);
            }

            @Override
            public void setPt1(AdjustPointIf pt1) {
                setAdjustPoint(0, pt1);
            }

            @Override
            public AdjustPointIf getPt2() {
                return getAdjustPoint(1);
            }

            @Override
            public void setPt2(AdjustPointIf pt2) {
                setAdjustPoint(1, pt2);
            }

            @Override
            public AdjustPointIf getPt3() {
                return getAdjustPoint(2);
            }

            @Override
            public void setPt3(AdjustPointIf pt3) {
                setAdjustPoint(2, pt3);
            }

            private AdjustPointIf getAdjustPoint(int idx) {
                XDDFAdjustPoint2D pt = getPoint(command, idx);
                return pt == null ? null : new AdjustPoint(pt);
            }

            private void setAdjustPoint(int idx, AdjustPointIf pt) {
                XDDFAdjustPoint2D xpt = getPoint(command, idx);
                if (xpt != null) {
                    xpt.setX(pt.getX());
                    xpt.setY(pt.getY());
                }
            }
        }

        private static final class ArcTo implements ArcToCommandIf {
            private final XDDFPathCommand command;

            private ArcTo(XDDFPathCommand command) {
                this.command = command;
            }

            @Override
            public String getHR() {
                return command.getHorizontalRadius();
            }

            @Override
            public void setHR(String hr) {
                command.setHorizontalRadius(hr);
            }

            @Override
            public String getWR() {
                return command.getVerticalRadius();
            }

            @Override
            public void setWR(String wr) {
                command.setVerticalRadius(wr);
            }

            @Override
            public String getStAng() {
                return command.getStartAngle();
            }

            @Override
            public void setStAng(String stAng) {
                command.setStartAngle(stAng);
            }

            @Override
            public String getSwAng() {
                return command.getSwingAngle();
            }

            @Override
            public void setSwAng(String swAng) {
                command.setSwingAngle(swAng);
            }
        }
    }
}
