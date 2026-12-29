# -*- coding: utf-8 -*-
"""
VDOT Permanent Stormwater Management (SWM) Basin Generator for MicroStation
===========================================================================

Creates a 3D model of a permanent SWM basin (dry extended-detention or wet pond)
in the active MicroStation 3D model. It also checks the design against VDOT
Drainage Manual Chapter 11 (July 2026 edition), the companion VDOT Road & Bridge
Standards, and the design criteria supplied by the user.

Run it from MicroStation (CONNECT / 2023+ / 2024 with PowerPlatformPython):
    Utilities > Python Manager > Load > VDOT_SWM_Basin_Generator.py > Run
or from the key-in field:
    python load "C:\\path\\VDOT_SWM_Basin_Generator.py"

Outside MicroStation the script opens in "preview only" mode, so the
geometry, checks and report can still be reviewed.

All inputs are in feet, cfs and inches as labelled. Elevations are absolute.

Existing ground from contours (Site tab):
    1. Draw (or select) a closed shape around the basin site - the area of interest.
    2. Set "Contour level contains" (default CONT) and click "Pick AOI Shape & Read
       Contours", then identify the shape (or pre-select it).
    3. Contour linework (lines, line strings, arcs, curves, complex chains) at true
       elevation on matching levels in the active model and displayed references,
       within the AOI plus buffer, is triangulated into a TIN. The basin floor,
       slopes, daylight / catch line, embankment, volumes and checks then follow
       that ground. Optionally the basin is centred in the shape, aligned to its
       long axis with the outlet downhill, and the design elevations are shifted
       to the ground.
    Terrain models in the active model / references (Scalable Mesh, civil terrain)
    are also read: their displayed contours (or facets) are used regardless of
    level, so contour display must be on in the view's display style. By
    default the basin is built on the contours exactly as displayed. "Terrain
    model Z = Auto-correct" instead rescales a Scalable Mesh whose Z was stored
    in feet inside a metre-based mesh (shown 3.28x too high) to true elevation.
    Cells are not searched.

Generated 3D elements (VDOT SWM level matrix, Hydraulics filter; all ByLevel color /
style / weight, levels taken from the attached dgnlib or created if missing):
    HYD_SWM_CONTOUR_PROP     proposed grade surface (floor, bench, slopes, crest, catch
                             slopes) + proposed contours
    HYD_SWM_CONTOUR_EXIST    existing-ground contours inside the basin footprint
    HYD_SWM_RISER            Std. SWM-1 (rectangular) or Std. SWM-DR (circular) riser,
                             orifices, trash rack (SWM-DR HDPE / galvanized steel table
                             dims, 8 adhesive bolts, access door), anti-vortex plate
    HYD_SWM_PIPE             RCP barrel, Std. SWM-DR cradle, anti-seep collars / diaphragm
    HYD_SWM_EMBANKMENT       embankment fill solid, cutoff trench, forebay berm
    HYD_SWM_SPILLWAY         emergency spillway lining, riprap aprons
    HYD_SWM_TEXT             contour elevation labels + calculation table
    HYD_SWM_WATER_*          POOL / WQ / DESIGN / Q100 water surfaces (WQ, DESIGN, Q100 off)
    HYD_SWM_ORIGIN           origin symbol at the basin insertion point (X0, Y0): local
                             X / Y / Z axis arrows (+X toward the outlet), node and ring

Item types (library "VDOT SWM Basin"): contour lines carry only their elevation; the
WQ / design / 100-yr water surfaces and the cutoff trench carry their own values.

Plan Sheet (Plan Sheet tab + "Plan Sheet..." button): a VDOT detail sheet modelled on
the 2D detail sheets - plan, Sections A-A and B-B with WQV / design (10-yr) / 100-yr
water surfaces, Basin Data table with the Ch. 11 check summary, legend, notes and
scale bars - in the VDOT title block. Output is a PDF and/or a DGN sheet model in the
active file. The DGN sheet copies the border from VDOT_Plan_Sheet_Border.dgn (kept
beside this script, or browse to another file); a built-in border is used if the
file is missing and is always used for the PDF.

Key criteria implemented (VDOT Drainage Manual Chapter 11 unless noted):
    * Freeboard: top of embankment >= 100-yr WSEL + 1.0 ft with an emergency
      spillway (Sec. 11.6 example Step 8); +2.0 ft when there is no emergency
      spillway (user criterion / VA SWM Handbook; editable).
    * Emergency (auxiliary) spillway crest >= design-storm storage WSEL + 1.0 ft,
      broad-crested weir Q = 2.6 L h^1.5, sized for the full Q100 with the
      principal spillway assumed blocked (allowed by the manual). The spillway
      must be in natural ground or have a non-erodible lining.
    * No emergency spillway: the principal spillway must pass Q100 with 50% clogging
      (Sec. 11.7.6.3).
    * Embankment: top width >= 10 ft, side slopes 3H:1V or flatter (Sec. 11.6.4).
      2H:1V is accepted only with documented geotechnical approval (user criterion).
    * Soils ML/CL (A-4 or finer); 4 ft minimum undercut/cutoff; seepage and slope
      stability analysis (FS >= 1.5); dam > 15 ft or permanent pool requires
      seepage control / zoned embankment (Sec. 11.6.4).
    * Basin grading: L:W >= 2:1 (3:1 desirable), wedge shape, bottom slope
      0.5% - 2%, side slopes <= 3:1 (4:1 where safety is a concern), depth to
      primary outflow <= 3 ft, otherwise fencing / safety bench (Sec. 11.6.5, 11.3.8).
    * Outlet works: Std. SWM-1 riser, RCP barrel with rubber-gasket joints
      (AASHTO PP-63, Approved List No. 14), full-length concrete cradle
      Std. SWM-DR, anti-seep collars / seepage control (Sec. 11.6.4, 11.7.6.3).
    * WQ volume drawdown >= 30 hr and a sediment forebay of ~10% of the
      detention volume (Table 11-7, Sec. 11.6.6).

This script is a concept / layout tool. Final design still requires reservoir
routing, seepage and slope stability analyses, structural design, and review
by the VDOT / DEQ approving authority.
"""

import math
import os
import sys
import time
import datetime
import json
import re

# --------------------------------------------------------------------------
# MicroStation Python (MSPy) imports - optional so the tool can be previewed
# --------------------------------------------------------------------------
HAVE_MSTN = False
try:
    from MSPyBentley import *            # noqa: F401,F403
    from MSPyBentleyGeom import *        # noqa: F401,F403
    from MSPyECObjects import *          # noqa: F401,F403
    from MSPyDgnPlatform import *        # noqa: F401,F403
    from MSPyDgnView import *            # noqa: F401,F403
    from MSPyMstnPlatform import *       # noqa: F401,F403
    HAVE_MSTN = True
except ImportError:
    HAVE_MSTN = False

from PyQt5.QtCore import Qt, QTimer, QPointF, QRectF, QSettings
from PyQt5.QtGui import QPixmap, QIcon, QColor, QPainter, QPen, QBrush, QPolygonF, QFont, QPainterPath
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QFormLayout, QLabel,
    QDoubleSpinBox, QSpinBox, QComboBox, QCheckBox, QPushButton, QTabWidget,
    QTextBrowser, QFrame, QScrollArea, QSplitter, QFileDialog, QMessageBox,
    QSizePolicy, QGroupBox, QTableWidget, QTableWidgetItem, QHeaderView, QLineEdit, QSizeGrip,
)

APP_TITLE = "VDOT Permanent SWM Basin Generator"
APP_AUTHOR = "Robert Ratliff"
BUILD_DATE = "2026-12-29"


def current_login():
    """User who is running the tool: the Bentley CONNECT (MicroStation) sign-in e-mail from the
    CONNECTION Client, else the Windows user name."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Bentley\CONNECTIONclient") as k:
            v = str(winreg.QueryValueEx(k, "IMSUserEmail")[0]).strip()
            if v:
                return v
    except Exception:
        pass
    return os.environ.get("USERNAME") or os.environ.get("USER") or "unknown"

# Title logo: official VDOT logo (same image as the other VDOT MicroStation tools), PNG 341x91,
# wrapped in an SVG on a white rounded card so it reads in both light and dark mode.
# A VDOT_logo.svg or VDOT_logo.png beside this script overrides the embedded copy.
LOGO_FILES = ("VDOT_logo.svg", "VDOT_logo.png")
VDOT_LOGO_PNG_B64 = (
    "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"
    "EyCQLT5pPQAAAABJRU5ErkJggg=="
)

# VDOT "V" icon (PNG 64x64) for the window title bar
VDOT_ICON_PNG_B64 = (
    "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"
)

LOGO_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" '
    'width="365" height="115" viewBox="0 0 365 115">'
    '<rect x="0.5" y="0.5" width="364" height="114" rx="14" fill="#FFFFFF" stroke="#D0D7DE"/>'
    '<image x="12" y="12" width="341" height="91" xlink:href="data:image/png;base64,%s"/>'
    '</svg>') % "".join(VDOT_LOGO_PNG_B64)
REF_MANUAL = "VDOT Drainage Manual Ch. 11 (Jul 2026)"
G = 32.2
EPS = 1e-9

PASS, WARN, FAIL, INFO = "PASS", "WARN", "FAIL", "INFO"


# ==========================================================================
#  2D / 3D geometry helpers (pure Python, units = feet, local basin frame)
#  Local frame: +X = basin long axis toward the outlet / dam, +Y = left of flow,
#  Z = absolute elevation. Origin = centre of the basin floor footprint.
# ==========================================================================
def v_add(a, b):
    return (a[0] + b[0], a[1] + b[1], a[2] + b[2])


def v_sub(a, b):
    return (a[0] - b[0], a[1] - b[1], a[2] - b[2])


def v_mul(a, s):
    return (a[0] * s, a[1] * s, a[2] * s)


def v_dot(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def v_cross(a, b):
    return (a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0])


def v_len(a):
    return math.sqrt(v_dot(a, a))


def v_unit(a):
    n = v_len(a)
    return (a[0] / n, a[1] / n, a[2] / n) if n > EPS else (0.0, 0.0, 0.0)


def lerp3(a, b, t):
    return (a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t, a[2] + (b[2] - a[2]) * t)


def poly_area_xy(poly):
    a = 0.0
    n = len(poly)
    for i in range(n):
        x1, y1 = poly[i][0], poly[i][1]
        x2, y2 = poly[(i + 1) % n][0], poly[(i + 1) % n][1]
        a += x1 * y2 - x2 * y1
    return abs(a) * 0.5


def line_intersect_2d(p1, d1, p2, d2):
    """Intersect lines p1 + t d1 and p2 + s d2 (2D). Returns (x, y) or None."""
    den = d1[0] * d2[1] - d1[1] * d2[0]
    if abs(den) < 1e-12:
        return None
    t = ((p2[0] - p1[0]) * d2[1] - (p2[1] - p1[1]) * d2[0]) / den
    return (p1[0] + t * d1[0], p1[1] + t * d1[1])


def offset_ring(poly, dist_fn, z_fn):
    """Offset a convex CCW polygon. Edge i (p_i -> p_i+1) moves outward by
    dist_fn(i) = (d_at_start, d_at_end); new vertices are intersections of
    adjacent offset lines. z_fn(x, y, i) gives the elevation of new vertex i."""
    n = len(poly)
    lines = []
    for i in range(n):
        a, b = poly[i], poly[(i + 1) % n]
        dx, dy = b[0] - a[0], b[1] - a[1]
        ln = math.hypot(dx, dy)
        if ln < 1e-9:
            # duplicate vertex: borrow the direction of the next non-degenerate edge
            for j in range(1, n):
                c, e = poly[(i + j) % n], poly[(i + j + 1) % n]
                dx, dy = e[0] - c[0], e[1] - c[1]
                ln = math.hypot(dx, dy)
                if ln >= 1e-9:
                    break
            if ln < 1e-9:
                raise ValueError("offset_ring: polygon has no non-zero edges")
        ux, uy = dx / ln, dy / ln
        nx, ny = uy, -ux
        da, db = dist_fn(i)
        pa = (a[0] + nx * da, a[1] + ny * da)
        pb = (b[0] + nx * db, b[1] + ny * db)
        dl = (pb[0] - pa[0], pb[1] - pa[1])
        if math.hypot(dl[0], dl[1]) < 1e-9:
            dl = (ux, uy)
        lines.append((pa, dl))
    out = []
    for i in range(n):
        lp = lines[(i - 1) % n]
        lc = lines[i]
        p = line_intersect_2d(lp[0], lp[1], lc[0], lc[1])
        if p is None:
            p = lc[0]
        out.append((p[0], p[1], z_fn(p[0], p[1], i)))
    return out


def fillet_poly(poly, r, nseg, z_fn):
    """Round every corner of a convex CCW polygon with a tangent arc of radius r
    (clamped so the straight edges keep >= 2% of their length).
    Returns (points, edge_start, r_used). edge_start[e] is the index of the vertex
    that starts the straight part of original edge e (p_e -> p_e+1)."""
    n = len(poly)
    if r <= 1e-6 or nseg < 1:
        return [tuple(q) for q in poly], list(range(n)), 0.0
    geo = []
    r_max = float("inf")
    for i in range(n):
        P, A, B = poly[i], poly[(i - 1) % n], poly[(i + 1) % n]
        u1 = v_unit((P[0] - A[0], P[1] - A[1], 0.0))
        u2 = v_unit((B[0] - P[0], B[1] - P[1], 0.0))
        turn = math.atan2(u1[0] * u2[1] - u1[1] * u2[0], u1[0] * u2[0] + u1[1] * u2[1])
        k = math.tan(max(turn, 1e-6) / 2.0)          # tangent length = r * k
        geo.append((P, u1, u2, turn, k))
    for i in range(n):
        ln = math.hypot(poly[(i + 1) % n][0] - poly[i][0], poly[(i + 1) % n][1] - poly[i][1])
        r_max = min(r_max, 0.98 * ln / (geo[i][4] + geo[(i + 1) % n][4]))
    r = min(r, r_max)
    out, edge_start = [], []
    for i in range(n):
        P, u1, u2, turn, k = geo[i]
        t = r * k
        T1 = (P[0] - u1[0] * t, P[1] - u1[1] * t)
        C = (T1[0] - u1[1] * r, T1[1] + u1[0] * r)      # inward (left) normal of incoming edge
        a0 = math.atan2(T1[1] - C[1], T1[0] - C[0])
        for s in range(nseg + 1):
            a = a0 + turn * s / float(nseg)
            x, y = C[0] + r * math.cos(a), C[1] + r * math.sin(a)
            out.append((x, y, z_fn(x, y)))
        edge_start.append(len(out) - 1)
    return out, edge_start, r


def clip_halfplane_x(poly, xmin):
    """Sutherland-Hodgman clip of a polygon to x >= xmin."""
    if not poly:
        return []
    out = []
    n = len(poly)
    for i in range(n):
        cur, nxt = poly[i], poly[(i + 1) % n]
        cin, nin = cur[0] >= xmin, nxt[0] >= xmin
        if cin:
            out.append(cur)
        if cin != nin:
            t = (xmin - cur[0]) / (nxt[0] - cur[0])
            out.append(lerp3(cur, nxt, t))
    return out


def bisect(f, lo, hi, it=60):
    flo = f(lo)
    for _ in range(it):
        mid = 0.5 * (lo + hi)
        fm = f(mid)
        if (fm > 0) == (flo > 0):
            lo, flo = mid, fm
        else:
            hi = mid
    return 0.5 * (lo + hi)


# ==========================================================================
#  Mesh part container
# ==========================================================================
class MeshPart(object):
    def __init__(self, name, level, rgb, transparency=0.0, weight=0):
        self.name = name
        self.level = level
        self.rgb = rgb
        self.transparency = transparency
        self.weight = weight
        self.elev = None
        self.faces = []

    def add(self, pts):
        pts = [p for i, p in enumerate(pts) if i == 0 or v_len(v_sub(p, pts[i - 1])) > 1e-6]
        if len(pts) > 2 and v_len(v_sub(pts[0], pts[-1])) < 1e-6:
            pts = pts[:-1]
        if len(pts) < 3:
            return
        # Drop degenerate (zero-area) faces
        nrm = (0.0, 0.0, 0.0)
        for i in range(1, len(pts) - 1):
            nrm = v_add(nrm, v_cross(v_sub(pts[i], pts[0]), v_sub(pts[i + 1], pts[0])))
        if v_len(nrm) < 1e-6:
            return
        self.faces.append(pts)

    def add_box(self, xmin, xmax, ymin, ymax, zmin, zmax):
        c = [(xmin, ymin, zmin), (xmax, ymin, zmin), (xmax, ymax, zmin), (xmin, ymax, zmin),
             (xmin, ymin, zmax), (xmax, ymin, zmax), (xmax, ymax, zmax), (xmin, ymax, zmax)]
        for f in ((0, 3, 2, 1), (4, 5, 6, 7), (0, 1, 5, 4), (1, 2, 6, 5), (2, 3, 7, 6), (3, 0, 4, 7)):
            self.add([c[k] for k in f])

    def add_plan_prism(self, plan, zbot, ztop):
        n = len(plan)
        self.add([(p[0], p[1], ztop) for p in plan])
        self.add([(p[0], p[1], zbot) for p in reversed(plan)])
        for i in range(n):
            a, b = plan[i], plan[(i + 1) % n]
            self.add([(a[0], a[1], zbot), (b[0], b[1], zbot), (b[0], b[1], ztop), (a[0], a[1], ztop)])


def frame_point(origin, u, v, w, a, b, c):
    """origin + a*u + b*v + c*w"""
    return (origin[0] + a * u[0] + b * v[0] + c * w[0],
            origin[1] + a * u[1] + b * v[1] + c * w[1],
            origin[2] + a * u[2] + b * v[2] + c * w[2])


def pipe_frame(p0, p1):
    """Orthonormal frame for a pipe axis: w = axis, u = horizontal lateral, v = 'up'."""
    w = v_unit(v_sub(p1, p0))
    u = v_unit(v_cross((0.0, 0.0, 1.0), w))
    if v_len(u) < 0.5:
        u = (0.0, 1.0, 0.0)
    v = v_unit(v_cross(w, u))
    return u, v, w


def add_extruded_profile(part, loop, cap_quads, origin, u, v, w, length):
    """Extrude a closed 2D profile loop [(a,b),...] along w by 'length'. cap_quads is a
    list of convex 2D polygons tiling the (possibly concave) profile for the end caps."""
    n = len(loop)
    for i in range(n):
        a, b = loop[i], loop[(i + 1) % n]
        part.add([frame_point(origin, u, v, w, a[0], a[1], 0.0),
                  frame_point(origin, u, v, w, b[0], b[1], 0.0),
                  frame_point(origin, u, v, w, b[0], b[1], length),
                  frame_point(origin, u, v, w, a[0], a[1], length)])
    for q in cap_quads:
        part.add([frame_point(origin, u, v, w, a, b, 0.0) for (a, b) in reversed(q)])
        part.add([frame_point(origin, u, v, w, a, b, length) for (a, b) in q])


def add_annular_tube(part, origin, u, v, w, length, r_in, outer_fn, nseg=24):
    """Hollow prism: circular hole r_in, outer boundary outer_fn(theta) -> radius."""
    angs = [2.0 * math.pi * k / nseg for k in range(nseg)]
    inner = [(r_in * math.cos(t), r_in * math.sin(t)) for t in angs]
    outer = [(outer_fn(t) * math.cos(t), outer_fn(t) * math.sin(t)) for t in angs]
    for k in range(nseg):
        k2 = (k + 1) % nseg
        for (ring, rev) in ((outer, False), (inner, True)):
            a, b = ring[k], ring[k2]
            q = [frame_point(origin, u, v, w, a[0], a[1], 0.0), frame_point(origin, u, v, w, b[0], b[1], 0.0),
                 frame_point(origin, u, v, w, b[0], b[1], length), frame_point(origin, u, v, w, a[0], a[1], length)]
            part.add(list(reversed(q)) if rev else q)
        for (c, rev) in ((0.0, True), (length, False)):
            q = [frame_point(origin, u, v, w, outer[k][0], outer[k][1], c),
                 frame_point(origin, u, v, w, outer[k2][0], outer[k2][1], c),
                 frame_point(origin, u, v, w, inner[k2][0], inner[k2][1], c),
                 frame_point(origin, u, v, w, inner[k][0], inner[k][1], c)]
            part.add(list(reversed(q)) if rev else q)


def add_cylinder(part, p0, p1, r, nseg=12):
    u, v, w = pipe_frame(p0, p1)
    length = v_len(v_sub(p1, p0))
    ring = [(r * math.cos(2 * math.pi * k / nseg), r * math.sin(2 * math.pi * k / nseg)) for k in range(nseg)]
    add_extruded_profile(part, ring, [ring], p0, u, v, w, length)


def add_cone(part, p0, p1, r, nseg=16):
    """Solid cone: base radius r at p0, apex at p1."""
    u, v, w = pipe_frame(p0, p1)
    ring = [frame_point(p0, u, v, w, r * math.cos(2 * math.pi * k / nseg), r * math.sin(2 * math.pi * k / nseg), 0.0)
            for k in range(nseg)]
    part.add(list(reversed(ring)))
    for k in range(nseg):
        part.add([ring[k], ring[(k + 1) % nseg], p1])


def add_origin_symbol(part, z0, a):
    """Origin marker at local (0, 0, z0), arm length a: X / Y / Z axis arrows, an octahedral
    node and a flat ring. Local axes, so it turns with the basin (+X toward the outlet)."""
    c = (0.0, 0.0, z0)
    for ax in ((1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0)):
        e = (ax[0] * 0.75 * a, ax[1] * 0.75 * a, z0 + ax[2] * 0.75 * a)
        tip = (ax[0] * a, ax[1] * a, z0 + ax[2] * a)
        add_cylinder(part, c, e, 0.035 * a, 12)
        add_cone(part, e, tip, 0.09 * a, 16)
    rn = 0.12 * a
    v6 = [(rn, 0.0, z0), (0.0, rn, z0), (-rn, 0.0, z0), (0.0, -rn, z0), (0.0, 0.0, z0 + rn), (0.0, 0.0, z0 - rn)]
    for k in range(4):
        k2 = (k + 1) % 4
        part.add([v6[k], v6[k2], v6[4]])
        part.add([v6[k2], v6[k], v6[5]])
    add_annular_tube(part, (0.0, 0.0, z0 - 0.01 * a), (1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0),
                     0.02 * a, 0.5 * a, lambda th: 0.56 * a, 32)


# ==========================================================================
#  Existing-ground TIN built from contours (design-file feet, world XY)
# ==========================================================================
def poly_area_centroid(poly):
    a = cx = cy = 0.0
    n = len(poly)
    for i in range(n):
        x1, y1 = poly[i][0], poly[i][1]
        x2, y2 = poly[(i + 1) % n][0], poly[(i + 1) % n][1]
        c = x1 * y2 - x2 * y1
        a += c
        cx += (x1 + x2) * c
        cy += (y1 + y2) * c
    if abs(a) < EPS:
        return 0.0, (sum(q[0] for q in poly) / n, sum(q[1] for q in poly) / n)
    return a / 2.0, (cx / (3.0 * a), cy / (3.0 * a))


def point_in_poly(x, y, poly):
    inside = False
    n = len(poly)
    j = n - 1
    for i in range(n):
        xi, yi = poly[i][0], poly[i][1]
        xj, yj = poly[j][0], poly[j][1]
        if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / (yj - yi + 1e-300) + xi:
            inside = not inside
        j = i
    return inside


def dist_to_poly_edges(x, y, poly):
    best = 1e300
    n = len(poly)
    for i in range(n):
        ax, ay = poly[i][0], poly[i][1]
        bx, by = poly[(i + 1) % n][0], poly[(i + 1) % n][1]
        dx, dy = bx - ax, by - ay
        L2 = dx * dx + dy * dy
        t = 0.0 if L2 < EPS else max(0.0, min(1.0, ((x - ax) * dx + (y - ay) * dy) / L2))
        ex, ey = ax + t * dx - x, ay + t * dy - y
        best = min(best, ex * ex + ey * ey)
    return math.sqrt(best)


def resample_polyline(pts, spacing):
    """Densify / thin a 3D polyline to roughly `spacing` ft between vertices."""
    if len(pts) < 2:
        return list(pts)
    out = [pts[0]]
    carry = 0.0
    for a, b in zip(pts[:-1], pts[1:]):
        seg = math.hypot(b[0] - a[0], b[1] - a[1])
        if seg < EPS:
            continue
        d = spacing - carry
        while d < seg:
            t = d / seg
            out.append((a[0] + t * (b[0] - a[0]), a[1] + t * (b[1] - a[1]), a[2] + t * (b[2] - a[2])))
            d += spacing
        carry = seg - (d - spacing)
    if out[-1] != pts[-1]:
        out.append(pts[-1])
    return out


def min_area_rect_axis(poly):
    """Direction (deg CCW from +X) and length/width of the minimum-area bounding rectangle."""
    best = None
    n = len(poly)
    for i in range(n):
        dx = poly[(i + 1) % n][0] - poly[i][0]
        dy = poly[(i + 1) % n][1] - poly[i][1]
        if math.hypot(dx, dy) < EPS:
            continue
        a = math.atan2(dy, dx)
        c, s = math.cos(a), math.sin(a)
        us = [q[0] * c + q[1] * s for q in poly]
        vs = [-q[0] * s + q[1] * c for q in poly]
        du, dv = max(us) - min(us), max(vs) - min(vs)
        if best is None or du * dv < best[0]:
            best = (du * dv, a, du, dv)
    if best is None:
        return 0.0, 0.0, 0.0
    _, a, du, dv = best
    if dv > du:
        a, du, dv = a + math.pi / 2, dv, du
    return math.degrees(a), du, dv


class GroundTIN(object):
    """Triangulated existing ground from contour vertices.

    Points are design-file feet (X, Y, Z). Triangulation uses matplotlib's
    Delaunay (shipped with MicroStation Python). Elevations outside the TIN
    hull fall back to a least-squares plane through all points.
    """

    def __init__(self, contours, aoi=None, source=""):
        self.contours = [c for c in contours if len(c) >= 2]
        self.aoi = aoi
        self.source = source
        pts = {}
        for c in self.contours:
            for q in c:
                pts[(round(q[0], 2), round(q[1], 2))] = q[2]
        if len(pts) < 3:
            raise ValueError("Need at least 3 distinct contour points to build a ground TIN.")
        self.xs = [k[0] for k in pts]
        self.ys = [k[1] for k in pts]
        self.zs = [pts[k] for k in pts]
        self.n_pts = len(self.xs)
        self.zmin, self.zmax = min(self.zs), max(self.zs)
        self._fit_plane()
        self._triangulate()
        self._build_grid()
        self._cache = {}

    def _fit_plane(self):
        n = float(self.n_pts)
        mx, my, mz = sum(self.xs) / n, sum(self.ys) / n, sum(self.zs) / n
        sxx = sxy = syy = sxz = syz = 0.0
        for x, y, z in zip(self.xs, self.ys, self.zs):
            dx, dy, dz = x - mx, y - my, z - mz
            sxx += dx * dx
            sxy += dx * dy
            syy += dy * dy
            sxz += dx * dz
            syz += dy * dz
        det = sxx * syy - sxy * sxy
        if abs(det) < EPS:
            a = b = 0.0
        else:
            a = (sxz * syy - syz * sxy) / det
            b = (syz * sxx - sxz * sxy) / det
        self.plane = (a, b, mz - a * mx - b * my)

    def plane_z(self, x, y):
        a, b, c = self.plane
        return a * x + b * y + c

    def _triangulate(self):
        try:
            import matplotlib.tri as mtri
        except Exception:
            raise RuntimeError("matplotlib is required for contour triangulation (ships with MicroStation Python).")
        x0, y0 = self.xs[0], self.ys[0]  # local shift keeps qhull well-conditioned at state-plane coordinates
        tri = mtri.Triangulation([x - x0 for x in self.xs], [y - y0 for y in self.ys])
        self.tris = []
        for t in tri.triangles:
            i, j, k = int(t[0]), int(t[1]), int(t[2])
            xa, ya, za = self.xs[i], self.ys[i], self.zs[i]
            xb, yb, zb = self.xs[j], self.ys[j], self.zs[j]
            xc, yc, zc = self.xs[k], self.ys[k], self.zs[k]
            det = (xb - xa) * (yc - ya) - (xc - xa) * (yb - ya)
            if abs(det) < 1e-8:
                continue
            # z = A x + B y + C over the triangle
            A = ((zb - za) * (yc - ya) - (zc - za) * (yb - ya)) / det
            B = ((xb - xa) * (zc - za) - (xc - xa) * (zb - za)) / det
            C = za - A * xa - B * ya
            self.tris.append((xa, ya, xb, yb, xc, yc, det, A, B, C))

    def _build_grid(self):
        self.gx0, self.gy0 = min(self.xs), min(self.ys)
        w = max(max(self.xs) - self.gx0, 1.0)
        h = max(max(self.ys) - self.gy0, 1.0)
        self.cell = max(math.sqrt(w * h / max(len(self.tris), 1)) * 2.0, 1.0)
        self.grid = {}
        for ti, t in enumerate(self.tris):
            xa, ya, xb, yb, xc, yc = t[:6]
            i0 = int((min(xa, xb, xc) - self.gx0) // self.cell)
            i1 = int((max(xa, xb, xc) - self.gx0) // self.cell)
            j0 = int((min(ya, yb, yc) - self.gy0) // self.cell)
            j1 = int((max(ya, yb, yc) - self.gy0) // self.cell)
            for i in range(i0, i1 + 1):
                for j in range(j0, j1 + 1):
                    self.grid.setdefault((i, j), []).append(ti)

    def find(self, x, y):
        key = (int((x - self.gx0) // self.cell), int((y - self.gy0) // self.cell))
        for ti in self.grid.get(key, ()):
            xa, ya, xb, yb, xc, yc, det = self.tris[ti][:7]
            l1 = ((xb - x) * (yc - y) - (xc - x) * (yb - y)) / det
            l2 = ((xc - x) * (ya - y) - (xa - x) * (yc - y)) / det
            if l1 >= -1e-9 and l2 >= -1e-9 and 1.0 - l1 - l2 >= -1e-9:
                return ti
        return -1

    def inside(self, x, y):
        return self.find(x, y) >= 0

    def z(self, x, y):
        key = (round(x, 3), round(y, 3))
        v = self._cache.get(key)
        if v is not None:
            return v
        ti = self.find(x, y)
        if ti >= 0:
            A, B, C = self.tris[ti][7:]
            v = A * x + B * y + C
        else:
            v = self.plane_z(x, y)
        if len(self._cache) > 200000:
            self._cache.clear()
        self._cache[key] = v
        return v


# ==========================================================================
#  Design inputs (defaults = a passing example design)
# ==========================================================================
# Plan sheet page sizes: page (w, h) in inches; the sheet is drawn full size (35 x 23) and fitted
SHEET_SIZES = ["Full size 35 x 23 in", "Half size 17.5 x 11.5 in", "11 x 17 in (fit to page)"]
SHEET_PAGES = {SHEET_SIZES[0]: (35.0, 23.0), SHEET_SIZES[1]: (17.5, 11.5), SHEET_SIZES[2]: (17.0, 11.0)}
SHEET_OUTPUTS = ["PDF + DGN sheet model", "PDF only", "DGN sheet model only"]

DEFAULTS = {
    # Site
    "x0": 0.0, "y0": 0.0, "rotation": 0.0, "units": "US Survey Foot",
    "z_eg": 100.0, "gx": 3.0, "gy": 0.0,
    "ground_src": "Contours in file (TIN)", "cont_filter": "CONT", "aoi_buffer": 150.0, "cont_spacing": 5.0,
    "aoi_place": True,
    "terrain_z": "As displayed (match contours in view)",
    # Basin
    "basin_type": "Dry Extended Detention",
    "L": 150.0, "W": 60.0, "inlet_ratio": 0.60, "z_bot": 96.0, "s_bot": 1.0,
    "corner_r": 10.0, "corner_seg": 8,
    "m_in": 3.0, "m_ex": 3.0, "geotech_ok": False,
    "bench": True, "z_bench": 99.0, "bench_w": 6.0, "z_pool": 99.0,
    # Embankment
    "top_w": 10.0, "z_top_override": 0.0, "soils_ok": True,
    "trench": True, "trench_d": 4.0, "trench_bw": 4.0,
    "stability_ok": False,
    # Hydrology / spillways
    "z_wq": 98.0, "z_des": 99.5, "z_100": 101.5, "q100": 60.0,
    "es": True, "fb_es": 1.0, "fb_noes": 2.0,
    "z_es_override": 0.0, "es_w_override": 0.0, "es_min_w": 8.0, "m_es": 3.0,
    "es_side": "+Y side", "es_offset": -35.0, "es_lining": "Vegetated (natural ground)",
    "es_full_q100": True,
    # Outlet works
    "riser_li": 4.0, "riser_wi": 4.0, "riser_t": 0.667, "z_riser": 98.5,
    "base_t": 1.5, "base_proj": 1.0, "wq_orifice_in": 1.75,
    "riser_shape": "Rectangular (Std. SWM-1)", "riser_id": "48", "rack_mat": "HDPE", "anti_vortex": False,
    "barrel_d_in": 24.0, "barrel_s": 1.0, "inv_in": 95.5,
    "pipe_mat": "RCP - rubber gasket joints (AASHTO PP-63, App. List 14)",
    "cradle": True, "cradle_side": 0.5, "cradle_base": 0.5,
    "seepage": "Anti-seep collars", "n_collars": 0, "collar_p": 2.0, "collar_t": 1.0,
    "apron": True, "apron_t": 1.5,
    # Options
    
    "forebay": True, "fb_berm_h": 1.5,
    "water": True, "trash_rack": True,
    "levels_off": True, "item_type": True,
    # Proposed contours
    "contours": True, "ct_int": 1.0, "ct_major": 5, "ct_label": "All contours",
    "ct_text_h": 2.0, "ct_label_sp": 100.0, "ct_exist": True,
    # Calculation table placed in the drawing
    "tbl_text_h": 2.0, "tbl_checks": True, "tbl_storage": True,
    # Plan sheet (VDOT detail sheet) title block / header
    "sh_basin_no": "1", "sh_route": "", "sh_project": "", "sh_sheet_no": "",
    "sh_pm": "", "sh_survey": "", "sh_design": "", "sh_sue": "",
    "sh_size": SHEET_SIZES[0], "sh_output": SHEET_OUTPUTS[0], "sh_border": "",
}

CT_LABEL_MODES = ["All contours", "Major contours only", "No labels"]

# VDOT SWM level matrix (Hydraulics level filter). Every element is placed ByLevel (color, style,
# weight). Levels come from the attached level library (Levels_element-templates_features.dgnlib)
# when available; otherwise they are created with these ByLevel defaults: (rgb, weight, purpose).
LV_PROP, LV_EXIST = "HYD_SWM_CONTOUR_PROP", "HYD_SWM_CONTOUR_EXIST"
LV_RISER, LV_PIPE = "HYD_SWM_RISER", "HYD_SWM_PIPE"
LV_EMB, LV_SPILL, LV_TEXT = "HYD_SWM_EMBANKMENT", "HYD_SWM_SPILLWAY", "HYD_SWM_TEXT"
LV_POOL, LV_WQ = "HYD_SWM_WATER_POOL", "HYD_SWM_WATER_WQ"
LV_DES, LV_Q100 = "HYD_SWM_WATER_DESIGN", "HYD_SWM_WATER_Q100"
LV_SHEET, LV_SHEET_GRID = "HYD_SWM_SHEET", "HYD_SWM_SHEET_GRID"
LV_ORIGIN = "HYD_SWM_ORIGIN"
LV_LIMIT = "HYD_SWM_GRADING_LIMITS"
LV_SHEET_WSEL = "HYD_SWM_SHEET_WSEL"
# rgb tuple, or an int = color-table index (0 = white on black / black on white backgrounds)
SWM_LEVELS = {
    LV_SHEET: (0, 1, "Plan sheet border, frames, titles, data table, notes, scale bars"),
    LV_SHEET_GRID: ((170, 170, 170), 0, "Plan sheet section grid and grid labels"),
    LV_SHEET_WSEL: ((0, 0, 255), 1, "Plan sheet water surface elevation lines, labels and symbols, blue"),
    LV_PROP: ((150, 92, 40), 1, "Proposed SWM basin contours & tie-in slope grading"),
    LV_EXIST: ((128, 128, 128), 1, "Existing terrain DTM contours within basin footprint"),
    LV_RISER: ((190, 190, 186), 4, "Principal spillway risers, weir notches, intake boxes"),
    LV_PIPE: ((214, 212, 204), 4, "Outlet barrels, spillway conduits, underdrain leads"),
    LV_EMB: ((104, 150, 72), 2, "Dam crest alignment, berms, embankment slope limits"),
    LV_SPILL: ((120, 120, 118), 2, "Emergency spillway crest, control section, riprap lining"),
    LV_TEXT: ((150, 92, 40), 2, "WQV/10-Yr/100-Yr elevation labels & dimensions"),
    LV_POOL: ((38, 98, 160), 1, "Permanent pool water surface"),
    LV_WQ: ((120, 200, 235), 1, "Water-quality volume water surface"),
    LV_DES: ((70, 150, 220), 1, "Design-storm water surface"),
    LV_Q100: ((35, 95, 200), 1, "100-yr water surface"),
    LV_ORIGIN: ((230, 0, 230), 2, "Basin origin symbol (insertion point, local X/Y/Z axes)"),
    LV_LIMIT: ((255, 0, 0), 1, "Grading limits (toe of slope / daylight line), red"),
}
# Component key (MeshPart.level) -> HYD_SWM level actually used in the design file
COMP_LEVEL = {
    "SWM-Proposed-Grade": LV_PROP, "SWM-Contour-Major": LV_PROP, "SWM-Contour-Minor": LV_PROP,
    "SWM-Contour-Existing": LV_EXIST,
    "SWM-Riser-SWM1": LV_RISER, "SWM-Orifice": LV_RISER, "SWM-Trash-Rack": LV_RISER,
    "SWM-Anti-Vortex": LV_RISER,
    "SWM-Barrel-RCP": LV_PIPE, "SWM-Cradle-SWMDR": LV_PIPE, "SWM-Seepage-Control": LV_PIPE,
    "SWM-Embankment": LV_EMB, "SWM-Cutoff-Trench": LV_EMB, "SWM-Forebay": LV_EMB,
    "SWM-Emergency-Spillway": LV_SPILL, "SWM-Riprap": LV_SPILL,
    "SWM-Contour-Text": LV_TEXT, "SWM-Calc-Table": LV_TEXT,
    "SWM-Water-PermanentPool": LV_POOL, "SWM-Water-WQ": LV_WQ,
    "SWM-Water-Design": LV_DES, "SWM-Water-Q100": LV_Q100,
    "SWM-Origin": LV_ORIGIN,
}
COLOR_BYLEVEL, WEIGHT_BYLEVEL, STYLE_BYLEVEL = 0xFFFFFFFF, 0xFFFFFFFF, 0x7FFFFFFF


def phys_level(key):
    return COMP_LEVEL.get(key, key)


# Levels whose display is turned off after the basin is placed (elements are still created)
LEVELS_OFF = [LV_Q100, LV_DES, LV_WQ]
# Levels with a live on/off switch on the Output tab
LEVEL_SWITCHES = LEVELS_OFF + [LV_ORIGIN]

ITEM_LIB = "VDOT SWM Basin"
ITEM_TYPE = "SWM Basin Element"
ITEM_PROPS = [("Component", "s"), ("Level", "s"), ("BasinID", "s"), ("BasinType", "s"),
              ("VDOTReference", "s"), ("Elevation", "d"), ("BasinFloor", "d"), ("RiserCrest", "d"),
              ("WQ_WSEL", "d"), ("Design_WSEL", "d"), ("Q100_WSEL", "d"), ("TopOfEmbankment", "d"),
              ("Storage100_cf", "d"), ("Barrel", "s"),
              ("Area_sf", "d"), ("Area_ac", "d"), ("AOI_Area_sf", "d"), ("AOI_Area_ac", "d")]
# Proposed contour lines carry only their elevation
CONTOUR_ITEM_TYPE = "SWM Proposed Contour"
# Water-surface levels get their own item type holding only that surface's elevation + calcs
_WATER_BASE = [("Elevation", "d"), ("Depth_ft", "d"), ("SurfaceArea_sf", "d"), ("SurfaceArea_ac", "d"),
               ("Volume_cf", "d"), ("Volume_acft", "d")]
WATER_ITEM_TYPES = {
    "SWM-Water-WQ": ("SWM Water Quality WSEL", _WATER_BASE + [("Drawdown_hr", "d"), ("WQOrifice_in", "d")]),
    "SWM-Water-Design": ("SWM Design Storm WSEL", list(_WATER_BASE)),
    "SWM-Water-Q100": ("SWM 100-yr WSEL", _WATER_BASE + [("Freeboard_ft", "d"), ("TopOfEmbankment", "d")]),
    "SWM-Cutoff-Trench": ("SWM Cutoff Trench", [
        ("Depth_ft", "d"), ("BottomWidth_ft", "d"), ("TopWidth_ft", "d"), ("SideSlope", "s"),
        ("Length_ft", "d"), ("BottomElev_min", "d"), ("BottomElev_max", "d"),
        ("Excavation_cy", "d"), ("MinDepthReq_ft", "d"), ("DepthCheck", "s"), ("VDOTReference", "s")]),
    "SWM-Trash-Rack": ("SWM Trash Rack", [
        ("Standard", "s"), ("Material", "s"), ("RiserID_in", "d"), ("RiserOD_in", "d"),
        ("TopDia_A_in", "d"), ("FrameDia_B_in", "d"), ("SkirtHeight_C_in", "d"), ("OpeningDepth_D_in", "d"),
        ("BoltCircle_E_in", "d"), ("Weight_lb", "d"), ("MountingHardware", "s"), ("AccessDoor", "s"),
        ("AntiVortexPlate", "s"), ("VDOTReference", "s")]),
}
LEVEL_REFS = {
    "SWM-Riser-SWM1": "VDOT Std. SWM-1 / SWM-DR riser",
    "SWM-Trash-Rack": "VDOT Std. SWM-DR trash rack",
    "SWM-Anti-Vortex": "VDOT Std. SWM-DR anti-vortex plate assembly",
    "SWM-Cradle-SWMDR": "VDOT Std. SWM-DR concrete cradle",
    "SWM-Barrel-RCP": "RCP barrel, rubber gasket joints (Sec. 11.6.4)",
    "SWM-Seepage-Control": "Seepage control (Sec. 11.6.4)",
    "SWM-Cutoff-Trench": "Cutoff / core trench (Sec. 11.6.4)",
    "SWM-Embankment": "Embankment (Sec. 11.6.4)",
    "SWM-Emergency-Spillway": "Auxiliary spillway (Sec. 11.6)",
}

BASIN_TYPES = ["Dry Extended Detention", "Wet Pond (permanent pool)"]

RISER_SHAPES = ["Rectangular (Std. SWM-1)", "Circular (Std. SWM-DR)"]
RISER_DIAS = ["30", "36", "48", "60", "72", "84", "96"]
RACK_MATS = ["HDPE", "Galvanized steel"]
# VDOT Std. SWM-DR circular riser trash racks, inches:
# riser I.D.: (riser O.D., top dia. A, frame dia. B, skirt height C, opening depth D, bolt circle E, weight lb)
TRASH_RACK_HDPE = {
    30: (44, 45, 30, 9.75, 6, 27, 46), 36: (50, 51, 36, 9.75, 9, 40, 82),
    48: (62, 63, 48, 12, 9, 53, 120), 60: (74, 75, 60, 12, 12, 66, 169),
    72: (86, 87, 72, 12, 12, 79, 227), 84: (100, 101, 84, 12, 15, 92, 290),
    96: (114, 115, 96, 12, 15, 105, 341),
}
# Galvanized steel: no weights in the standard; 36 in. riser O.D. listed as 50 / 58 in. (50 used)
TRASH_RACK_GALV = {
    30: (44, 42, 28.5, 10.5, 7, 27, None), 36: (50, 48, 41.5, 13, 13, 40, None),
    48: (62, 60, 54.5, 13, 23, 53, None), 60: (74, 72, 67.5, 17, 25, 66, None),
    72: (86, 84, 80.5, 17, 22, 79, None), 84: (100, 96, 93.5, 22, 27, 92, None),
    96: (114, 108, 105.5, 22, 27, 105, None),
}
RACK_HARDWARE = '1/2" dia. x 6" adhesive bolts, flat washers & self-locking nuts, 8 equally spaced on bolt circle E'


def trash_rack_spec(riser_id_in, material):
    """Std. SWM-DR trash rack row + access-door rule for a circular riser."""
    rid = int(riser_id_in)
    galv = material.startswith("Galv")
    od, a, b, c, d, e, wt = (TRASH_RACK_GALV if galv else TRASH_RACK_HDPE)[rid]
    # metal: door when 36 in. dia. and larger or >= 75 lb; HDPE: door when 48 in. dia. and larger
    door = (rid >= 36 or (wt or 0) >= 75) if galv else rid >= 48
    return {"id": rid, "od": od, "A": a, "B": b, "C": c, "D": d, "E": e, "wt": wt, "door": door,
            "mat": "Galvanized steel" if galv else "HDPE"}
PIPE_MATERIALS = ["RCP - rubber gasket joints (AASHTO PP-63, App. List 14)",
                  "RCP - mortar / non-gasketed joints", "HDPE", "CMP"]
SEEPAGE_TYPES = ["Anti-seep collars", "Filter diaphragm"]
ES_LININGS = ["Vegetated (natural ground)", "Riprap (Class AI/I)", "Concrete / EC-3 lining"]
UNIT_CHOICES = ["US Survey Foot", "International Foot"]
GROUND_SOURCES = ["Planar (typed values)", "Contours in file (TIN)"]
TERRAIN_Z_MODES = ["As displayed (match contours in view)", "Auto-correct m/ft unit mismatch"]
ELEV_KEYS = ["z_bot", "z_bench", "z_pool", "z_wq", "z_des", "z_100", "z_riser", "inv_in",
             "z_es_override", "z_top_override"]   # shifted together when snapping to ground


# ==========================================================================
#  Basin design engine
# ==========================================================================
class BasinDesign(object):
    def __init__(self, p, ground=None, light=False):
        self.p = dict(DEFAULTS)
        self.p.update(p)
        self.light = light          # True = skip cut/fill (trial designs for fix suggestions)
        self.checks = []
        self.notes = []
        self.r = {}
        self.tin = ground if (ground is not None and self.p["ground_src"].startswith("Contours")) else None
        a = math.radians(self.p["rotation"])
        self._c, self._s = math.cos(a), math.sin(a)
        self._compute()

    # ---------------------------------------------------------------- utils
    def chk(self, status, title, detail, ref):
        self.checks.append((status, title, detail, ref))

    def to_world(self, x, y):
        return (self.p["x0"] + x * self._c - y * self._s, self.p["y0"] + x * self._s + y * self._c)

    def to_local(self, X, Y):
        dx, dy = X - self.p["x0"], Y - self.p["y0"]
        return (dx * self._c + dy * self._s, -dx * self._s + dy * self._c)

    def ea(self, e):
        """Index of the start vertex of the straight part of original edge e
        (0 = -Y side, 1 = outlet end, 2 = +Y side, 3 = inlet end)."""
        return self.E[e]

    def eb(self, e):
        return (self.E[e] + 1) % self.NV

    def emid(self, ring, e):
        return lerp3(ring[self.ea(e)], ring[self.eb(e)], 0.5)

    def zg(self, x, y):
        if self.tin is not None:
            X, Y = self.to_world(x, y)
            return self.tin.z(X, Y)
        p = self.p
        return p["z_eg"] - p["gx"] / 100.0 * x - p["gy"] / 100.0 * y

    def ring_in(self, z):
        """Horizontal interior ring (finished grade) at elevation z."""
        p = self.p
        if self.has_bench and z > self.z_bench + 1e-6:
            d = p["m_in"] * (z - self.z_bench)
            return offset_ring(self.bench_out, lambda i: (d, d), lambda x, y, i: z)
        r0 = self.R0
        return offset_ring(r0, lambda i: (p["m_in"] * (z - r0[i][2]), p["m_in"] * (z - r0[(i + 1) % len(r0)][2])),
                           lambda x, y, i: z)

    def x_wet(self, z):
        p = self.p
        s = p["s_bot"] / 100.0
        if s < 1e-9:
            return -1e9 if z >= self.z_out else 1e9
        return p["L"] / 2.0 - (z - self.z_out) / s

    def water_poly(self, z):
        if z <= self.z_out + 1e-6:
            return []
        return clip_halfplane_x(self.ring_in(min(z, self.z_top)), self.x_wet(z))

    def area(self, z):
        poly = self.water_poly(z)
        return poly_area_xy(poly) if len(poly) >= 3 else 0.0

    def volume_between(self, z1, z2, dz=0.05):
        if z2 <= z1:
            return 0.0
        n = max(2, int(math.ceil((z2 - z1) / dz)))
        h = (z2 - z1) / n
        v = 0.0
        a_prev = self.area(z1)
        for k in range(1, n + 1):
            a = self.area(z1 + k * h)
            v += 0.5 * (a_prev + a) * h
            a_prev = a
        return v

    def z_ch(self, x, y):
        """Elevation of the emergency spillway channel surface (inf where no notch)."""
        if not self.es_geom:
            return 1e9
        c, d_e, n_e, B, m = self.es_geom
        if x * n_e[0] + y * n_e[1] <= 0.0:
            return 1e9
        lat = abs((x - c[0]) * d_e[0] + (y - c[1]) * d_e[1])
        return self.z_sp + max(0.0, lat - B / 2.0) / m

    # -------------------------------------------------------------- compute
    def _compute(self):
        p = self.p
        r = self.r
        L, W = p["L"], p["W"]
        w_in = W * p["inlet_ratio"]
        s = p["s_bot"] / 100.0
        self.z_out = p["z_bot"]
        z_inl = self.z_out + s * L
        R0 = [(-L / 2, -w_in / 2, z_inl), (L / 2, -W / 2, self.z_out),
              (L / 2, W / 2, self.z_out), (-L / 2, w_in / 2, z_inl)]
        self.R0, self.E, r["corner_r"] = fillet_poly(
            R0, max(0.0, p["corner_r"]), int(p["corner_seg"]),
            lambda x, y: self.z_out + s * (L / 2.0 - x))
        self.NV = len(self.R0)
        r["z_inlet_floor"] = z_inl
        wet = p["basin_type"].startswith("Wet")
        self.wet = wet

        # ---- top of embankment (freeboard)
        fb_req = p["fb_es"] if p["es"] else p["fb_noes"]
        z_top_auto = math.ceil((p["z_100"] + fb_req) * 10.0 - 1e-6) / 10.0
        self.z_top = p["z_top_override"] if p["z_top_override"] > 0 else z_top_auto
        r["fb_req"] = fb_req
        r["z_top"] = self.z_top

        # ---- safety bench
        self.has_bench = bool(p["bench"]) and (z_inl < p["z_bench"] < self.z_top)
        self.z_bench = p["z_bench"]
        if self.has_bench:
            r0 = self.R0
            zb = self.z_bench
            bin_ = offset_ring(r0, lambda i: (p["m_in"] * (zb - r0[i][2]), p["m_in"] * (zb - r0[(i + 1) % len(r0)][2])),
                               lambda x, y, i: zb)
            self.bench_in = bin_
            self.bench_out = offset_ring(bin_, lambda i: (p["bench_w"], p["bench_w"]), lambda x, y, i: zb)

        # ---- emergency spillway crest
        if p["es"]:
            self.z_sp = p["z_es_override"] if p["z_es_override"] > 0 else round(p["z_des"] + 1.0, 2)
        else:
            self.z_sp = None
        r["z_sp"] = self.z_sp

        # ---- interior rings
        R_top_in = self.ring_in(self.z_top)
        self.R_top_in = R_top_in
        crest_out = offset_ring(R_top_in, lambda i: (p["top_w"], p["top_w"]), lambda x, y, i: self.z_top)
        self.crest_out = crest_out
        crest_cl = offset_ring(R_top_in, lambda i: (p["top_w"] / 2, p["top_w"] / 2), lambda x, y, i: self.z_top)
        self.crest_cl = crest_cl

        # ---- catch (toe / daylight) ring, per vertex
        m_e = p["m_ex"]
        toe, fill_v = [], []
        for i in range(self.NV):
            def pt_at(delta, i=i, up=None):
                ring = offset_ring(crest_out, lambda k: (delta, delta), lambda x, y, k: 0.0)
                return ring[i]
            z0 = self.zg(crest_out[i][0], crest_out[i][1])
            is_fill = z0 < self.z_top
            fill_v.append(is_fill)
            sign = -1.0 if is_fill else 1.0

            def f(delta, i=i, sign=sign):
                q = pt_at(delta)
                return (self.z_top + sign * delta / m_e) - self.zg(q[0], q[1])
            hi = 5.0
            while hi < 5000 and (f(hi) > 0) == (f(0.0) > 0):
                hi *= 2.0
            dlt = bisect(f, 0.0, hi) if hi < 5000 else 0.0
            q = pt_at(dlt)
            toe.append((q[0], q[1], self.z_top + sign * dlt / m_e))
        self.toe, self.fill_v = toe, fill_v
        self.has_berm = any(fill_v)

        # spillway exterior ring (fill vertices only)
        if self.z_sp is not None:
            ext_sp = []
            for i in range(self.NV):
                if fill_v[i] and toe[i][2] < self.z_sp < self.z_top:
                    d = m_e * (self.z_top - self.z_sp)
                    q = offset_ring(crest_out, lambda k: (d, d), lambda x, y, k: self.z_sp)[i]
                    ext_sp.append(q)
                else:
                    ext_sp.append(crest_out[i])
            self.ext_sp = ext_sp
        else:
            self.ext_sp = None

        # ---- interior ring at existing ground (per vertex)
        rin_g = []
        for i in range(self.NV):
            zlo = self.R0[i][2]

            def fi(z, i=i):
                q = self.ring_in(z)[i]
                return z - self.zg(q[0], q[1])
            if fi(self.z_top) <= 0:
                rin_g.append(R_top_in[i])
            elif fi(zlo) >= 0:
                rin_g.append(self.R0[i])
            else:
                zz = bisect(fi, zlo, self.z_top)
                q = self.ring_in(zz)[i]
                rin_g.append((q[0], q[1], zz))
        self.rin_g = rin_g

        # ---- interior profile (finished grade)
        prof = [self.R0]
        levels = []
        if self.has_bench:
            prof.append(self.bench_in)
            prof.append(self.bench_out)
        if self.z_sp is not None:
            zlo = self.z_bench if self.has_bench else max(v[2] for v in self.R0)
            if zlo < self.z_sp < self.z_top:
                levels.append(self.z_sp)
        for z in sorted(levels):
            prof.append(self.ring_in(z))
        prof.append(R_top_in)
        self.n_interior = len(prof)
        prof.append(crest_out)
        if self.ext_sp is not None:
            prof.append(self.ext_sp)
        prof.append(toe)
        self.grade_rings = prof

        # ---- riser & barrel
        self.circ = p["riser_shape"].startswith("Circ")
        if self.circ:
            self.rack = trash_rack_spec(p["riser_id"], p["rack_mat"])
            li = wi = self.rack["id"] / 12.0
            t = (self.rack["od"] - self.rack["id"]) / 24.0
        else:
            self.rack = None
            li, wi, t = p["riser_li"], p["riser_wi"], p["riser_t"]
        self.riser_li, self.riser_wi, self.riser_t = li, wi, t
        lo, wo = li + 2 * t, wi + 2 * t
        self.riser_x = L / 2.0 - lo / 2.0 - 2.0
        r["riser_outer"] = (lo, wo)
        D = p["barrel_d_in"] / 12.0
        tw = (p["barrel_d_in"] / 12.0 + 1.0) / 12.0         # ASTM C76 Wall B: t(in) = D(ft) + 1
        self.D, self.tw, self.OD = D, tw, D + 2 * tw
        x_start = self.riser_x + li / 2.0
        x_toe = self.emid(toe, 1)[0]
        x_end = max(x_toe + 3.0, self.emid(crest_out, 1)[0] + 3.0)
        self.x_start, self.x_end = x_start, x_end
        Lh = x_end - x_start
        self.inv_out = p["inv_in"] - p["barrel_s"] / 100.0 * Lh
        r["barrel_L"] = math.hypot(Lh, p["inv_in"] - self.inv_out)
        r["inv_out"] = self.inv_out
        r["zg_outlet"] = self.zg(x_end, 0.0)

        # ---- emergency spillway geometry
        self.es_geom = None
        if p["es"]:
            e = 2 if p["es_side"].startswith("+") else 0
            a, b = crest_cl[self.ea(e)], crest_cl[self.eb(e)]
            d_e = v_unit((b[0] - a[0], b[1] - a[1], 0.0))
            n_e = (d_e[1], -d_e[0], 0.0)
            mid = lerp3(a, b, 0.5)
            off = p["es_offset"] * (-1.0 if e == 2 else 1.0)   # +offset = toward outlet (+X)
            c = (mid[0] + d_e[0] * off, mid[1] + d_e[1] * off, self.z_sp)
            h = p["z_100"] - self.z_sp
            q_req_full = p["q100"]
            self.edge_es = e
            r["es_h"] = h
            r["es_edge_len"] = v_len(v_sub(b, a))
            r["es_c"] = c
            self._principal_capacity()
            q_req = q_req_full if p["es_full_q100"] else max(0.0, q_req_full - r["Qp"])
            if h > 0.05:
                L_req = q_req / (2.6 * h ** 1.5)
            else:
                L_req = float("inf")
            r["es_L_req"] = L_req
            B = p["es_w_override"] if p["es_w_override"] > 0 else (
                max(p["es_min_w"], math.ceil(L_req)) if math.isfinite(L_req) else p["es_min_w"])
            r["es_B"] = B
            r["Qes"] = 2.6 * B * max(h, 0.0) ** 1.5
            self.es_geom = (c, d_e, n_e, B, p["m_es"])
        else:
            self._principal_capacity()

        # ---- hydraulics / storage
        self._stage_storage()
        self._drawdown()
        self._seepage()
        self._forebay()
        if not self.light:
            self._volumes()
        self._buoyancy()
        self._checks()

    # ------------------------------------------------------- hydraulics
    def _principal_capacity(self):
        p, r = self.p, self.r
        h_w = max(0.0, p["z_100"] - p["z_riser"])
        li, wi = self.riser_li, self.riser_wi
        if self.circ:
            P, A_top = math.pi * li, math.pi * li * li / 4.0
        else:
            P, A_top = 2.0 * (li + wi), li * wi
        Qw = 3.0 * P * h_w ** 1.5                                   # sharp-crested weir, C = 3.0
        Qo = 0.6 * A_top * math.sqrt(2 * G * h_w) if h_w > 0 else 0.0  # riser top as orifice
        D = p["barrel_d_in"] / 12.0
        A = math.pi * D * D / 4.0
        L_b = self.r.get("barrel_L", 60.0)
        n = 0.013
        Kp = 5087.0 * n * n / (p["barrel_d_in"] ** (4.0 / 3.0))
        inv_out = getattr(self, "inv_out", p["inv_in"] - p["barrel_s"] / 100.0 * 50.0)
        H = max(0.0, p["z_100"] - (inv_out + D / 2.0))
        Qb = A * math.sqrt(2 * G * H / (1.0 + 0.5 + 1.0 + Kp * L_b)) if H > 0 else 0.0  # Ke=0.5, Kb=1.0
        r["Qp_weir"], r["Qp_orif"], r["Qp_barrel"] = Qw, Qo, Qb
        r["Qp"] = min(Qw, Qo, Qb)

    def _stage_storage(self):
        p, r = self.p, self.r
        z0 = self.z_out
        rows = []
        z = math.floor(z0 * 2) / 2.0
        if z < z0:
            z += 0.5
        zs = [z0] + [z + 0.5 * k for k in range(0, 200) if z + 0.5 * k <= self.z_top + 1e-6]
        zs = sorted(set([round(v, 3) for v in zs] + [p["z_wq"], p["z_des"], p["z_100"], self.z_top]))
        vol, prev = 0.0, z0
        for zz in zs:
            if zz < z0:
                continue
            vol += self.volume_between(prev, zz)
            prev = zz
            rows.append((zz, self.area(zz), vol))
        r["stage_storage"] = rows

        def V(z):
            return self.volume_between(z0, z)
        r["V_wq"] = V(p["z_wq"]) - (V(p["z_pool"]) if self.wet else 0.0)
        r["V_des"] = V(p["z_des"]) - (V(p["z_pool"]) if self.wet else 0.0)
        r["V_100"] = V(p["z_100"]) - (V(p["z_pool"]) if self.wet else 0.0)
        r["V_pool"] = V(p["z_pool"]) if self.wet else 0.0

    def _drawdown(self):
        p, r = self.p, self.r
        d = p["wq_orifice_in"] / 12.0
        A = math.pi * d * d / 4.0
        z_inv = p["z_pool"] if self.wet else self.z_out
        zc = z_inv + d / 2.0
        z, t = p["z_wq"], 0.0
        dz = 0.02
        while z > zc + dz and A > 0:
            zm = z - dz / 2
            Q = 0.6 * A * math.sqrt(2 * G * (zm - zc))
            t += self.area(zm) * dz / Q
            z -= dz
        r["drawdown_hr"] = t / 3600.0
        r["orifice_inv"] = z_inv

    def _seepage(self):
        p, r = self.p, self.r
        y = max(0.0, p["z_100"] - p["inv_in"])
        s = p["barrel_s"] / 100.0
        Ls = y * (p["m_in"] + 4.0) * (1.0 + s / (0.25 - s)) if s < 0.25 else 0.0
        r["Ls"] = Ls
        n_req = int(math.ceil(0.15 * Ls / (2.0 * p["collar_p"]))) if p["collar_p"] > 0 else 99
        r["n_collars_req"] = max(1, n_req)
        r["n_collars"] = p["n_collars"] if p["n_collars"] > 0 else r["n_collars_req"]

    def _forebay(self):
        p, r = self.p, self.r
        r["fb_on"] = bool(p["forebay"])
        if not p["forebay"]:
            return
        target = 0.10 * max(r["V_des"], 0.0)
        w_in = p["W"] * p["inlet_ratio"]
        h = p["fb_berm_h"]
        Lf = target / max(w_in * h, 1.0)
        Lf = min(max(Lf, 10.0), p["L"] / 3.0)
        x_f = -p["L"] / 2.0 + Lf
        w_f = w_in + (p["W"] - w_in) * (Lf / p["L"])
        r["fb_L"], r["fb_x"] = Lf, x_f
        r["fb_V"] = Lf * 0.5 * (w_in + w_f) * h
        r["fb_target"] = target

    def _volumes(self):
        """Cut / fill by integrating the finished grade surface against existing ground."""
        cut = fill = 0.0
        for f in self.grade_faces():
            for k in range(1, len(f) - 1):
                tri = (f[0], f[k], f[k + 1])
                hs = [q[2] - self.zg(q[0], q[1]) for q in tri]
                a = 0.5 * abs((tri[1][0] - tri[0][0]) * (tri[2][1] - tri[0][1]) -
                              (tri[2][0] - tri[0][0]) * (tri[1][1] - tri[0][1]))
                if a < 1e-9:
                    continue
                pos = self._tri_pos_integral(hs)
                neg = self._tri_pos_integral([-h for h in hs])
                fill += a * pos
                cut += a * neg
        self.r["fill_cy"] = fill / 27.0
        self.r["cut_cy"] = cut / 27.0

    @staticmethod
    def _tri_pos_integral(h):
        """Mean of max(h,0) over a triangle with linear h at vertices."""
        hs = sorted(h)
        if hs[0] >= 0:
            return sum(hs) / 3.0
        if hs[2] <= 0:
            return 0.0
        if hs[1] <= 0:      # one positive vertex
            hp = hs[2]
            return hp ** 3 / (3.0 * (hp - hs[0]) * (hp - hs[1]))
        hn = hs[0]          # one negative vertex -> total minus negative piece
        neg = (-hn) ** 3 / (3.0 * (hs[1] - hn) * (hs[2] - hn))
        return sum(hs) / 3.0 + neg

    def _buoyancy(self):
        p, r = self.p, self.r
        lo, wo = r["riser_outer"]
        bl, bw = lo + 2 * p["base_proj"], wo + 2 * p["base_proj"]
        h_wall = p["z_riser"] - p["inv_in"]
        f_area = math.pi / 4.0 if self.circ else 1.0
        v_walls = f_area * (lo * wo - self.riser_li * self.riser_wi) * h_wall
        v_base = bl * bw * p["base_t"]
        weight = 150.0 * (v_walls + v_base)
        h_sub = max(0.0, min(p["z_100"], p["z_riser"]) - p["inv_in"])
        uplift = 62.4 * (f_area * lo * wo * h_sub + v_base)
        r["buoy_fs"] = weight / uplift if uplift > 0 else 99.0

    # ------------------------------------------------------- compliance
    def _checks(self):
        p, r = self.p, self.r
        ref = REF_MANUAL
        fb = self.z_top - p["z_100"]
        # existing-ground source
        if self.tin is not None:
            tin = self.tin
            self.chk(INFO, "Existing ground source",
                     "TIN from %d contour(s), %d points, El. %.2f - %.2f%s" %
                     (len(tin.contours), tin.n_pts, tin.zmin, tin.zmax,
                      (" (%s)" % tin.source) if tin.source else ""), "Contours read from design file")
            footprint = [self.to_world(q[0], q[1]) for q in self.toe] + \
                        [self.to_world(self.x_end, 0.0)]
            out_tin = sum(1 for q in footprint if not tin.inside(q[0], q[1]))
            out_aoi = 0
            if tin.aoi:
                out_aoi = sum(1 for q in footprint if not point_in_poly(q[0], q[1], tin.aoi))
            if out_tin:
                self.chk(WARN, "Ground coverage",
                         "%d of %d catch/outlet points fall outside the contour TIN; ground there is "
                         "extrapolated from a best-fit plane. Enlarge the AOI buffer or move the basin." %
                         (out_tin, len(footprint)), "Survey coverage")
            elif out_aoi:
                self.chk(WARN, "Area of interest",
                         "%d of %d catch/outlet points lie outside the picked AOI shape." %
                         (out_aoi, len(footprint)), "Site layout")
            else:
                self.chk(PASS, "Ground coverage", "Full grading footprint lies inside the contour TIN%s." %
                         (" and AOI shape" if tin.aoi else ""), "Survey coverage")
        elif p["ground_src"].startswith("Contours"):
            self.chk(WARN, "Existing ground source",
                     "Contours selected but none loaded - using the planar ground values.", "Pick an AOI shape")
        # elevation order
        z_low = p["z_pool"] if self.wet else self.z_out
        order_ok = self.z_out <= z_low < p["z_wq"] <= p["z_des"] < p["z_100"] < self.z_top
        self.chk(PASS if order_ok else FAIL, "Stage order",
                 "Floor %.2f%s < WQ %.2f <= Design %.2f < Q100 %.2f < Top %.2f" %
                 (self.z_out, (" / Pool %.2f" % p["z_pool"]) if self.wet else "", p["z_wq"], p["z_des"],
                  p["z_100"], self.z_top), "Input consistency")
        # freeboard
        need = p["fb_es"] if p["es"] else p["fb_noes"]
        self.chk(PASS if fb >= need - 1e-6 else FAIL, "Embankment freeboard",
                 "Top %.2f - Q100 WSEL %.2f = %.2f ft (req. %.1f ft %s emergency spillway)" %
                 (self.z_top, p["z_100"], fb, need, "with" if p["es"] else "without"),
                 ref + " Sec. 11.6 Step 8; VA SWM Handbook" if not p["es"] else ref + " Sec. 11.6 Step 8")
        # slopes
        for key, label in (("m_in", "Interior side slope"), ("m_ex", "Exterior side slope")):
            m = p[key]
            if m >= 3.0 - 1e-6:
                st, d = PASS, "%.1fH:1V (3H:1V or flatter)" % m
            elif m >= 2.0 - 1e-6 and p["geotech_ok"]:
                st, d = WARN, "%.1fH:1V accepted ONLY with documented geotechnical / structural approval" % m
            else:
                st, d = FAIL, "%.1fH:1V is steeper than 3H:1V%s" % (m, "" if m >= 2.0 else " and the 2H:1V absolute limit")
            self.chk(st, label, d, ref + " Sec. 11.6.4 / 11.6.5")
        depth100 = p["z_100"] - self.z_out
        if p["m_in"] < 4.0 and depth100 > 3.0:
            self.chk(INFO, "Safety slope", "Ponded depth %.1f ft: use 4H:1V interior slopes or show safety fencing on the plans" % depth100,
                     ref + " Sec. 11.6.5")
        # top width
        if p["corner_r"] > r["corner_r"] + 0.05:
            self.chk(WARN, "Corner radius", "Requested %.1f ft reduced to %.1f ft to fit the floor edges" %
                     (p["corner_r"], r["corner_r"]), ref + " Sec. 11.6.5")
        self.chk(PASS if p["top_w"] >= 10.0 - 1e-6 else FAIL, "Embankment top width",
                 "%.1f ft (min. 10 ft)" % p["top_w"], ref + " Sec. 11.6.4")
        # length-to-width
        w_avg = 0.5 * (p["W"] + p["W"] * p["inlet_ratio"])
        lw = p["L"] / w_avg
        st = PASS if lw >= 3.0 - 1e-6 else (WARN if lw >= 2.0 - 1e-6 else FAIL)
        self.chk(st, "Length : width ratio", "%.2f : 1 (min. 2:1, desirable 3:1); wedge shape, wider at outlet: %s" %
                 (lw, "yes" if p["inlet_ratio"] < 1.0 else "no"), ref + " Sec. 11.6.5")
        # bottom slope
        sb = p["s_bot"]
        if self.wet:
            self.chk(INFO, "Bottom slope", "%.2f%% (wet pond floor below permanent pool)" % sb, ref + " Sec. 11.6.5")
        else:
            self.chk(PASS if 0.5 - 1e-6 <= sb <= 2.0 + 1e-6 else FAIL, "Dry basin bottom slope",
                     "%.2f%% (0.5%% - 2%%)" % sb, ref + " Sec. 11.6.5")
        # depths
        d_primary = p["z_riser"] - (p["z_pool"] if self.wet else self.z_out)
        self.chk(PASS if d_primary <= 3.0 + 1e-6 else WARN, "Depth to primary outflow",
                 "%.2f ft from %s to riser crest (<= 3 ft if possible; otherwise fence + safety bench)" %
                 (d_primary, "permanent pool" if self.wet else "basin bottom"), ref + " Sec. 11.6.5")
        d_wq = p["z_wq"] - (p["z_pool"] if self.wet else self.z_out)
        d_des = p["z_des"] - (p["z_pool"] if self.wet else self.z_out)
        self.chk(PASS if d_wq <= 2.0 + 1e-6 and d_des <= 4.0 + 1e-6 else WARN, "Ponded depths",
                 "WQ %.2f ft (desirable ~2 ft); design storm %.2f ft (desirable ~4 ft)" % (d_wq, d_des),
                 ref + " Sec. 11.6.4")
        if depth100 > 3.0:
            self.chk(INFO, "Safety fencing",
                     "100-yr ponded depth %.1f ft > 3 ft: fencing may be required (not modeled; show on plans)" % depth100,
                     ref + " Sec. 11.3.8")
            self.chk(PASS if self.has_bench else WARN, "Safety bench",
                     "Safety bench %s" % ("provided at El. %.2f, %.0f ft wide" % (self.z_bench, p["bench_w"]) if self.has_bench else "recommended (depth > 3 ft)"),
                     ref + " Sec. 11.6.5")
        self.chk(INFO, "Maintenance access", "Provide 10-ft wide maintenance access with gate sized for equipment (Std. PE-1)",
                 ref + " Sec. 11.3.8")
        # dam height
        if self.has_berm:
            toes = [self.toe[i][2] for i in range(self.NV) if self.fill_v[i]]
            H = self.z_top - min(toes + [self.zg(self.x_end, 0.0)])
        else:
            H = 0.0
        r["dam_H"] = H
        if H > 15.0 or self.wet:
            self.chk(WARN, "Embankment seepage design",
                     "Dam height %.1f ft%s: homogeneous embankment with seepage controls or zoned embankment per DEQ" %
                     (H, " / permanent pool" if self.wet else ""), ref + " Sec. 11.6.4")
        else:
            self.chk(PASS, "Embankment height", "%.1f ft above downstream toe (<= 15 ft)" % H, ref + " Sec. 11.6.4")
        self.chk(PASS if p["soils_ok"] else WARN, "Embankment / foundation soils",
                 "ML or CL (AASHTO A-4 or finer) %s; otherwise undercut >= 4 ft or use liner/membrane trench" %
                 ("confirmed" if p["soils_ok"] else "NOT confirmed"), ref + " Sec. 11.6.4")
        if self.has_berm:
            self.chk(PASS if (p["trench"] and p["trench_d"] >= 4.0 - 1e-6) else WARN, "Cutoff / core trench",
                     "%s" % ("%.1f ft deep x %.1f ft bottom width" % (p["trench_d"], p["trench_bw"]) if p["trench"] else "not provided"),
                     ref + " Sec. 11.6.4")
        self.chk(PASS if p["stability_ok"] else WARN, "Seepage & slope stability analysis",
                 "FS >= 1.5 for normal pool and rapid drawdown: %s" % ("documented" if p["stability_ok"] else "required - not yet documented"),
                 ref + " Sec. 11.6.4")
        # emergency spillway
        q100 = p["q100"]
        if p["es"]:
            self.chk(PASS if self.z_sp >= p["z_des"] + 1.0 - 1e-6 else FAIL, "Auxiliary spillway crest",
                     "Crest %.2f >= design-storm WSEL %.2f + 1.0 ft" % (self.z_sp, p["z_des"]), ref + " Sec. 11.6 Step 7")
            h = r["es_h"]
            if h <= 0.05:
                self.chk(FAIL, "Auxiliary spillway head", "100-yr WSEL is not above the spillway crest", ref + " Sec. 11.6 Step 7")
            else:
                self.chk(PASS if r["es_B"] >= r["es_L_req"] - 1e-6 else FAIL, "Auxiliary spillway width",
                         "Q = 2.6 L h^1.5, h = %.2f ft -> L req. %.1f ft; provided %.1f ft (%s)" %
                         (h, r["es_L_req"], r["es_B"], "principal assumed blocked" if p["es_full_q100"] else "Q100 - principal"),
                         ref + " Sec. 11.6 Step 7")
            tot = r["Qes"] + r["Qp"]
            self.chk(PASS if tot >= q100 - 1e-6 else FAIL, "100-yr conveyance (no overtopping)",
                     "Principal %.1f + auxiliary %.1f = %.1f cfs vs Q100 %.1f cfs" % (r["Qp"], r["Qes"], tot, q100),
                     ref + " Sec. 11.6 / 11.7.6.3")
            c = r["es_c"]
            zg_c = self.zg(c[0], c[1])
            natural = self.z_sp <= zg_c + 1e-6
            lining = p["es_lining"]
            if natural:
                st, d = PASS, "Control section El. %.2f is in cut (existing ground %.2f)" % (self.z_sp, zg_c)
            elif not lining.startswith("Vegetated"):
                st, d = WARN, "Control section is %.2f ft above existing ground (on fill) - non-erodible lining: %s" % (self.z_sp - zg_c, lining)
            else:
                st, d = FAIL, "Control section is %.2f ft above existing ground (on fill) with vegetated lining - relocate to natural ground or armour" % (self.z_sp - zg_c)
            self.chk(st, "Spillway in natural ground", d, ref + " Sec. 11.6.6 / DEQ")
            need_len = r["es_B"] + 2 * p["m_es"] * (self.z_top - self.z_sp) + 10.0
            self.chk(PASS if need_len <= r["es_edge_len"] - 2 * abs(p["es_offset"]) else WARN, "Spillway fits embankment side",
                     "Notch top width %.0f ft on %.0f ft straight crest side (offset %.0f ft); keep the notch off the rounded corners" % (need_len - 10.0, r["es_edge_len"], p["es_offset"]),
                     "Geometry")
        else:
            cap = 0.5 * r["Qp"]
            self.chk(PASS if cap >= q100 - 1e-6 else FAIL, "Principal spillway (no auxiliary)",
                     "50%% clogged capacity %.1f cfs vs Q100 %.1f cfs (weir %.0f / orifice %.0f / barrel %.0f)" %
                     (cap, q100, r["Qp_weir"], r["Qp_orif"], r["Qp_barrel"]), ref + " Sec. 11.7.6.3")
        # outlet works
        self.chk(INFO, "Principal spillway capacity at Q100",
                 "%.1f cfs (riser weir %.0f, riser orifice %.0f, barrel pipe-flow %.0f cfs)" %
                 (r["Qp"], r["Qp_weir"], r["Qp_orif"], r["Qp_barrel"]), "VESCH Std. 3.14 method")
        self.chk(PASS if p["z_wq"] <= p["z_riser"] <= p["z_des"] else WARN, "Riser crest",
                 "%s riser crest El. %.2f (between WQ and design WSEL)" % ("Std. SWM-DR circular" if self.circ else "Std. SWM-1", p["z_riser"]),
                 ref + " Sec. 11.7.6.3")
        if self.circ:
            rk = self.rack
            if p["trash_rack"]:
                self.chk(PASS, "Trash rack (Std. SWM-DR)",
                         '%s rack on %d" I.D. / %d" O.D. riser: A %g", B %g", C %g", D %g", E %g"%s' %
                         (rk["mat"], rk["id"], rk["od"], rk["A"], rk["B"], rk["C"], rk["D"], rk["E"],
                          (", approx. %d lb" % rk["wt"]) if rk["wt"] else ""), "VDOT Std. SWM-DR")
                self.chk(INFO, "Trash rack mounting", RACK_HARDWARE, "VDOT Std. SWM-DR")
                if rk["door"]:
                    self.chk(INFO, "Trash rack access door",
                             "Required (%s): hinged, lockable, min. 2' x 2' clear opening" %
                             ("metal rack 36 in. dia. and larger or 75 lb and heavier" if rk["mat"].startswith("Galv")
                              else "HDPE rack 48 in. dia. and larger"), "VDOT Std. SWM-DR")
                else:
                    self.chk(PASS, "Trash rack access door",
                             "Not required (%s)" % ("metal rack under 36 in. and under 75 lb" if rk["mat"].startswith("Galv")
                                                    else "HDPE rack under 48 in."), "VDOT Std. SWM-DR")
            else:
                self.chk(WARN, "Trash rack (Std. SWM-DR)", "No trash rack on the circular riser", "VDOT Std. SWM-DR")
        if p["anti_vortex"]:
            self.chk(INFO, "Anti-vortex plate assembly",
                     "Mounted on top of the riser as specified on plans; cost incl. in SWM structure bid price", "VDOT Std. SWM-DR")
        ok_mat = p["pipe_mat"].startswith("RCP - rubber")
        self.chk(PASS if ok_mat else FAIL, "Barrel pipe material", p["pipe_mat"], ref + " Sec. 11.6.4")
        self.chk(PASS if p["cradle"] else FAIL, "Concrete cradle",
                 "Full length riser to outlet per Std. SWM-DR: %s" % ("provided" if p["cradle"] else "MISSING"), ref + " Sec. 11.6.4 / 11.7.6.3")
        if p["seepage"].startswith("Anti"):
            n = r["n_collars"]
            self.chk(PASS if n >= r["n_collars_req"] else FAIL, "Anti-seep collars",
                     "%d collar(s), %.1f ft projection; req. %d (Ls = %.1f ft, +15%% seepage length)" %
                     (n, p["collar_p"], r["n_collars_req"], r["Ls"]), "VESCH Std. 3.14; " + ref + " Sec. 11.6.4")
        else:
            self.chk(PASS, "Seepage control", "Filter diaphragm around barrel (design per DEQ / NRCS)", ref + " Sec. 11.6.4")
        self.chk(PASS if self.p["inv_in"] <= self.z_out + 1e-6 else WARN, "Barrel invert at riser",
                 "%.2f (basin outlet floor %.2f)" % (p["inv_in"], self.z_out), "Geometry")
        zgo = r["zg_outlet"]
        if self.inv_out > zgo + 0.1:
            self.chk(FAIL, "Barrel outlet", "Outlet invert %.2f is above existing ground %.2f" % (self.inv_out, zgo), "Geometry")
        else:
            self.chk(PASS if zgo - self.inv_out <= 3.0 else INFO, "Barrel outlet",
                     "Outlet invert %.2f, ground %.2f%s" % (self.inv_out, zgo, "" if zgo - self.inv_out <= 3.0 else " - outfall channel required"),
                     "Geometry")
        self.chk(PASS if r["buoy_fs"] >= 1.25 else WARN, "Riser flotation",
                 "FS = %.2f (empty riser); base loaded with Class I stone per manual" % r["buoy_fs"], ref + " Sec. 11.7.6.3")
        # water quality
        dd = r["drawdown_hr"]
        self.chk(PASS if dd >= 30.0 else FAIL, "WQV drawdown time",
                 "%.1f hr through %.2f in. orifice (>= 30 hr)" % (dd, p["wq_orifice_in"]), ref + " Table 11-7")
        if self.wet:
            pd = p["z_pool"] - self.z_out
            self.chk(PASS if pd <= 3.0 + 1e-6 else WARN, "Permanent pool depth", "%.1f ft (3 ft max if possible); drain valve required" % pd,
                     ref + " Table 11-7")
        if p["forebay"]:
            self.chk(PASS if r["fb_V"] >= r["fb_target"] - 1e-6 else WARN, "Sediment forebay",
                     "%.0f cf vs 10%% of detention volume %.0f cf (length %.0f ft)" % (r["fb_V"], r["fb_target"], r["fb_L"]),
                     ref + " Sec. 11.6.6")
        else:
            self.chk(FAIL if not self.wet else WARN, "Sediment forebay", "Required for ED / enhanced ED basins", ref + " Sec. 11.6.6 / Table 11-7")

    # ================================================================ geometry
    def _stations(self, rings, dense_edge=None):
        st = []
        base = rings[-1]
        n_v = len(base)
        for i in range(n_v):
            a, b = base[i], base[(i + 1) % n_v]
            ln = math.hypot(b[0] - a[0], b[1] - a[1])
            if i == dense_edge and self.es_geom and ln > 1e-6:
                st.extend((i, t) for t in self._notch_ts(rings, i, a, b, ln))
                continue
            n = max(1, int(math.ceil(ln / 10.0)))
            for k in range(n):
                st.append((i, k / float(n)))
        return st

    def _notch_ts(self, rings, i, a, b, ln):
        """Edge parameters for the spillway side: fine (~1 ft) only across the notch and its side
        slopes, exact breaks at the notch bottom / top corners, and 10 ft spacing elsewhere."""
        c, d_e, n_e, B, m = self.es_geom
        la = (a[0] - c[0]) * d_e[0] + (a[1] - c[1]) * d_e[1]
        lb = (b[0] - c[0]) * d_e[0] + (b[1] - c[1]) * d_e[1]
        if abs(lb - la) < 1e-9:
            return [0.0]
        zmax = max(max(q[2] for q in rg) for rg in rings)
        if self.tin is not None:
            zmax += 10.0
        half_top = B / 2.0 + m * max(0.0, zmax - self.z_sp)
        zone = half_top + 3.0

        def t_of(lat):
            return (lat - la) / (lb - la)
        ts = set()
        n = max(1, int(math.ceil(ln / 10.0)))
        for k in range(n):
            ts.add(k / float(n))
        t0, t1 = sorted((t_of(-zone), t_of(zone)))
        t0, t1 = max(0.0, t0), min(1.0, t1)
        if t1 > t0:
            nz = max(1, int(math.ceil((t1 - t0) * ln / 1.0)))
            for k in range(nz + 1):
                ts.add(t0 + (t1 - t0) * k / float(nz))
        for lat in (-B / 2.0, B / 2.0):
            ts.add(t_of(lat))
        ts = sorted(t for t in ts if 0.0 <= t < 1.0)
        out = []
        for t in ts:
            if not out or (t - out[-1]) * ln > 0.05:
                out.append(t)
        return out

    def _daylight(self, prev, q):
        """Re-intersect the outer slope segment prev->q with the TIN (exact catch line between corners)."""
        dx, dy, dz = q[0] - prev[0], q[1] - prev[1], q[2] - prev[2]
        if math.hypot(dx, dy) < 1e-6 or abs(dz) < 1e-4:
            return q

        def f(t):
            return prev[2] + t * dz - self.zg(prev[0] + t * dx, prev[1] + t * dy)
        f0 = f(0.0)
        if (f0 > 0) != (dz < 0) or abs(f0) < 1e-9:
            return (prev[0], prev[1], prev[2]) if abs(f0) < 1e-9 else q
        hi = 1.0
        while hi < 64.0 and (f(hi) > 0) == (f0 > 0):
            hi *= 2.0
        if (f(hi) > 0) == (f0 > 0):
            return q
        t = bisect(f, 0.0, hi)
        return (prev[0] + t * dx, prev[1] + t * dy, prev[2] + t * dz)

    def _sweep(self, part, rings, closed_profile, zfun, daylight=False):
        stations = self._stations(rings, self.ea(self.edge_es) if self.es_geom else None)
        grid = []
        J0 = len(rings)
        for (i, t) in stations:
            col = []
            for jj, ring in enumerate(rings):
                q = lerp3(ring[i], ring[(i + 1) % len(ring)], t)
                if daylight and self.tin is not None and jj == J0 - 1 and t > 0.0:
                    pv = lerp3(rings[jj - 1][i], rings[jj - 1][(i + 1) % len(ring)], t)
                    q = self._daylight(pv, q)
                col.append((q[0], q[1], zfun(q)))
            grid.append(col)
        S, J = len(grid), len(rings)
        jmax = J if closed_profile else J - 1
        for s_ in range(S):
            s2 = (s_ + 1) % S
            for j in range(jmax):
                j2 = (j + 1) % J
                part.add([grid[s_][j], grid[s2][j], grid[s2][j2], grid[s_][j2]])
        return grid, stations

    def _build_grade(self, part):
        def zf(q):
            return min(q[2], self.z_ch(q[0], q[1]))
        self._sweep(part, self.grade_rings, False, zf, daylight=True)
        part.add(list(reversed(self.R0)))

    def grade_faces(self):
        """Finished-grade faces, swept once per design (volumes, contours and the 3D model share them)."""
        gf = getattr(self, "_grade_cache", None)
        if gf is None:
            part = MeshPart("tmp", "", (0, 0, 0))
            self._build_grade(part)
            gf = self._grade_cache = part.faces
        return gf

    def build_parts(self):
        p = self.p
        parts = []

        def new(name, level, rgb, tr=0.0):
            m = MeshPart(name, level, rgb, tr)
            parts.append(m)
            return m

        # ---------------- proposed grade surface
        grade = new("Proposed grade", "SWM-Proposed-Grade", (176, 150, 104), 0.0)
        grade.faces = [list(f) for f in self.grade_faces()]

        # ---------------- embankment fill solid
        if self.has_berm:
            emb = new("Embankment", "SWM-Embankment", (104, 150, 72), 0.0)
            inner = []
            for ring in self.grade_rings[:self.n_interior]:
                rr = []
                for i in range(self.NV):
                    q = ring[i]
                    rr.append(self.rin_g[i] if q[2] < self.zg(q[0], q[1]) - 1e-6 else q)
                inner.append(rr)
            toe_fill = [self.toe[i] if self.fill_v[i] else self.crest_out[i] for i in range(self.NV)]
            prof = [self.rin_g] + inner + [self.crest_out]
            if self.ext_sp is not None:
                prof.append(self.ext_sp)
            prof.append(toe_fill)

            def zf(q):
                return max(min(q[2], self.z_ch(q[0], q[1])), min(q[2], self.zg(q[0], q[1])))
            self._sweep(emb, prof, True, zf, daylight=True)

            # ---------------- cutoff trench
            if p["trench"]:
                tr = new("Cutoff trench", "SWM-Cutoff-Trench", (140, 100, 60), 0.35)
                cl = self.crest_cl
                d, bw = p["trench_d"], p["trench_bw"]

                def ring_off(off, dz):
                    return offset_ring(cl, lambda i: (off, off),
                                       lambda x, y, i: min(self.zg(x, y), self.z_top) - dz)
                rings = [ring_off(-(bw / 2 + d), 0.0), ring_off(-bw / 2, d), ring_off(bw / 2, d), ring_off(bw / 2 + d, 0.0)]
                self._sweep_plain(tr, rings, True)

        # ---------------- riser (Std. SWM-1 rectangular / Std. SWM-DR circular)
        riser = new("Riser SWM-DR" if self.circ else "Riser SWM-1", "SWM-Riser-SWM1", (190, 190, 186), 0.0)
        t = self.riser_t
        li, wi = self.riser_li, self.riser_wi
        xr = self.riser_x
        lo, wo = li + 2 * t, wi + 2 * t
        z0, z1 = p["inv_in"], p["z_riser"]
        x0, x1 = xr - lo / 2, xr + lo / 2
        y0, y1 = -wo / 2, wo / 2
        UX, UY, UZ = (1.0, 0.0, 0.0), (0.0, 1.0, 0.0), (0.0, 0.0, 1.0)
        if self.circ:
            add_annular_tube(riser, (xr, 0.0, z0), UX, UY, UZ, z1 - z0, li / 2.0, lambda th: lo / 2.0, 32)
        else:
            riser.add_box(x0, x1, y0, y0 + t, z0, z1)
            riser.add_box(x0, x1, y1 - t, y1, z0, z1)
            riser.add_box(x0, x0 + t, y0 + t, y1 - t, z0, z1)
            riser.add_box(x1 - t, x1, y0 + t, y1 - t, z0, z1)
        bp = p["base_proj"]
        riser.add_box(x0 - bp, x1 + bp, y0 - bp, y1 + bp, z0 - p["base_t"], z0)

        # orifice marker on upstream face
        orf = new("Orifices", "SWM-Orifice", (30, 30, 30), 0.0)
        d_o = p["wq_orifice_in"] / 12.0
        zc = self.r["orifice_inv"] + d_o / 2.0
        add_cylinder(orf, (x0 - 0.05, 0.0, zc), (x0 + t + 0.05, 0.0, zc), d_o / 2.0, 16)

        rack_top = z1
        if p["trash_rack"]:
            rack = new("Trash rack", "SWM-Trash-Rack", (70, 70, 74), 0.0)
            bar = 0.08
            if self.circ:
                # Std. SWM-DR rack (schematic): skirt C over the riser top, frame ring B on the crest,
                # bars of opening depth D at top dia. A, top grate, 8 adhesive bolts on bolt circle E
                rk = self.rack
                A, B, C, D, E = (rk[k] / 12.0 for k in ("A", "B", "C", "D", "E"))
                R = max(A / 2.0, lo / 2.0 + 0.06)
                add_annular_tube(rack, (xr, 0.0, z1 - C), UX, UY, UZ, C, lo / 2.0 + 0.01, lambda th: R, 32)
                add_annular_tube(rack, (xr, 0.0, z1), UX, UY, UZ, 0.17, max(B / 2.0 - 0.17, 0.1), lambda th: B / 2.0, 32)
                nb = max(12, int(2 * math.pi * R / 0.5))
                for k in range(nb):
                    th = 2 * math.pi * k / nb
                    bx, by = xr + (R - 0.04) * math.cos(th), (R - 0.04) * math.sin(th)
                    add_cylinder(rack, (bx, by, z1), (bx, by, z1 + D), 0.04, 6)
                zt = z1 + D
                add_annular_tube(rack, (xr, 0.0, zt), UX, UY, UZ, bar, R - 0.12, lambda th: R, 32)
                yy = -R + 0.25
                while yy < R - 0.1:
                    hx = math.sqrt(max(R * R - yy * yy, 0.0)) - 0.06
                    rack.add_box(xr - hx, xr + hx, yy - bar / 2, yy + bar / 2, zt, zt + bar)
                    yy += 0.5
                for k in range(8):
                    th = 2 * math.pi * k / 8 + math.pi / 8
                    bx, by = xr + E / 2.0 * math.cos(th), E / 2.0 * math.sin(th)
                    add_cylinder(rack, (bx, by, z1 + 0.25 - 0.5), (bx, by, z1 + 0.25), 0.25 / 12.0, 8)
                rack_top = zt + bar
                if rk["door"]:                      # hinged lockable access door, 2' x 2' clear opening
                    hd = 1.0 + bar
                    for (ax, bx_, ay, by_) in ((-hd, hd, -hd, -1.0), (-hd, hd, 1.0, hd), (-hd, -1.0, -1.0, 1.0), (1.0, hd, -1.0, 1.0)):
                        rack.add_box(xr + ax, xr + bx_, ay, by_, rack_top, rack_top + bar)
                    add_cylinder(rack, (xr - hd, -1.0, rack_top + bar * 1.5), (xr - hd, 1.0, rack_top + bar * 1.5), 0.05, 8)
                    rack_top += bar
            else:
                yy = y0
                while yy <= y1 + 1e-6:                  # top grate bars
                    rack.add_box(x0, x1, yy - bar / 2, yy + bar / 2, z1, z1 + 0.25)
                    yy += 0.5
                rack.add_box(x0, x0 + bar, y0, y1, z1, z1 + 0.25)
                rack.add_box(x1 - bar, x1, y0, y1, z1, z1 + 0.25)
                rack_top = z1 + 0.25
            hw = max(1.0, d_o + 1.0)                 # WQ orifice cage
            zt = zc + hw
            zb = max(self.r["orifice_inv"] - 0.25, z0)
            yy = -hw
            while yy <= hw + 1e-6:
                rack.add_box(x0 - 1.0, x0 - 1.0 + bar, yy - bar / 2, yy + bar / 2, zb, zt)
                yy += 0.25
            rack.add_box(x0 - 1.0, x0, -hw, hw, zt, zt + bar)
            for ys in (-hw, hw):
                rack.add_box(x0 - 1.0, x0, ys - bar / 2, ys + bar / 2, zb, zt)

        if p["anti_vortex"]:
            # anti-vortex plate assembly on top of the riser: horizontal plate on crossed splitter plates
            av = new("Anti-vortex plate", "SWM-Anti-Vortex", (110, 110, 116), 0.0)
            zp = max(z1 + 1.0, rack_top + 0.25)
            pt = 0.04
            if self.circ:
                Rp = max(self.rack["A"] / 24.0, lo / 2.0) + 0.5
                add_cylinder(av, (xr, 0.0, zp), (xr, 0.0, zp + pt), Rp, 32)
                hx = hy = Rp * 0.7
            else:
                av.add_box(x0 - 0.5, x1 + 0.5, y0 - 0.5, y1 + 0.5, zp, zp + pt)
                hx, hy = lo / 2.0, wo / 2.0
            av.add_box(xr - hx, xr + hx, -pt / 2, pt / 2, z1, zp)
            av.add_box(xr - pt / 2, xr + pt / 2, -hy, hy, z1, zp)

        # ---------------- barrel (RCP)
        pa = (self.x_start, 0.0, p["inv_in"] + self.D / 2.0)
        pb = (self.x_end, 0.0, self.inv_out + self.D / 2.0)
        u, v, w = pipe_frame(pa, pb)
        Lp = v_len(v_sub(pb, pa))
        rcp = new("RCP barrel", "SWM-Barrel-RCP", (214, 212, 204), 0.0)
        ro = self.OD / 2.0
        add_annular_tube(rcp, pa, u, v, w, Lp, self.D / 2.0, lambda th: ro, 24)

        if p["cradle"]:
            cr = new("Concrete cradle", "SWM-Cradle-SWMDR", (150, 150, 146), 0.0)
            wc = ro + p["cradle_side"]
            vb = -ro - p["cradle_base"]
            nseg = 12
            arc = [(ro * math.cos(math.pi + math.pi * k / nseg), ro * math.sin(math.pi + math.pi * k / nseg)) for k in range(nseg + 1)]
            loop = [(wc, 0.0), (wc, vb), (-wc, vb), (-wc, 0.0)] + arc[:-1] + [(ro, 0.0)]
            # loop order: right-top, right-bottom, left-bottom, left-top, arc from left (-ro,0) through bottom to right
            caps = [[(wc, 0.0), (ro, 0.0), (ro, vb), (wc, vb)], [(-ro, 0.0), (-wc, 0.0), (-wc, vb), (-ro, vb)]]
            for k in range(nseg):
                a, b = arc[k], arc[k + 1]
                caps.append([a, (a[0], vb), (b[0], vb), b])
            cstart = v_add(pa, v_mul(w, (lo / 2 - li / 2)))          # from riser outer face
            add_extruded_profile(cr, loop, caps, cstart, u, v, w, Lp - (lo / 2 - li / 2))

        # ---------------- seepage control
        if p["seepage"].startswith("Anti"):
            sc = new("Anti-seep collars", "SWM-Seepage-Control", (205, 168, 92), 0.0)
            n = self.r["n_collars"]
            a_half = ro + p["collar_p"]
            first = (x1 - self.x_start) + 2.0
            span = max(min(self.r["Ls"], Lp - 4.0) - first, 0.0)
            sp = span / max(n - 1, 1)
            for k in range(n):
                dist = first + (k * sp if n > 1 else span / 2.0)
                dist = min(dist, Lp - p["collar_t"] - 1.0)
                o = v_add(pa, v_mul(w, dist))
                add_annular_tube(sc, o, u, v, w, p["collar_t"], ro,
                                 lambda th: a_half / max(abs(math.cos(th)), abs(math.sin(th))), 24)
        else:
            sc = new("Filter diaphragm", "SWM-Seepage-Control", (226, 205, 150), 0.4)
            xc = self.emid(self.crest_cl, 1)[0] + p["top_w"] / 2.0
            dist = xc - self.x_start
            o = v_add(pa, v_mul(w, dist))
            half = 3.0 * self.OD
            zb = o[2] - ro - 2.0
            zt = min(o[2] + ro + 3.0 * self.OD, self.z_top - 2.0)
            sc.add_box(o[0] - 1.5, o[0] + 1.5, -half, half, zb, zt)

        # ---------------- riprap outlet protection (VESCH 3.18 min. tailwater)
        if p["apron"]:
            rp = new("Riprap", "SWM-Riprap", (120, 120, 118), 0.0)
            Do = self.D
            Q = max(self.r["Qp"], 1.0)
            La = max(1.8 * Q / Do ** 1.5 + 7.0 * Do, 10.0)
            self.r["apron_L"] = La
            w1, w2 = 3.0 * Do, 3.0 * Do + La
            xe = self.x_end
            plan = [(xe, -w1 / 2), (xe + La, -w2 / 2), (xe + La, w2 / 2), (xe, w1 / 2)]
            zt = self.inv_out
            rp.add_plan_prism(plan, zt - p["apron_t"], zt)

        # ---------------- emergency spillway lining + exit apron
        if self.es_geom:
            c, d_e, n_e, B, m = self.es_geom
            lin_rgb = (108, 160, 80) if p["es_lining"].startswith("Veg") else ((125, 125, 122) if p["es_lining"].startswith("Rip") else (200, 200, 196))
            es = new("Emergency spillway", "SWM-Emergency-Spillway", lin_rgb, 0.0)
            # profile points across the embankment on the spillway side at lateral offsets -B/2..B/2
            e = self.edge_es
            rings = self.grade_rings
            j0 = 0
            for j, ring in enumerate(rings):
                if ring[self.ea(e)][2] >= self.z_sp - 1e-6 or ring[self.eb(e)][2] >= self.z_sp - 1e-6:
                    j0 = j
                    break
            # project each ring onto the channel centre line through c along n_e
            def ring_pt(ring, lat):
                a, b = ring[self.ea(e)], ring[self.eb(e)]
                base = (c[0] + d_e[0] * lat, c[1] + d_e[1] * lat)
                dirn = (b[0] - a[0], b[1] - a[1])
                pnt = line_intersect_2d(base, (n_e[0], n_e[1]), (a[0], a[1]), dirn)
                if pnt is None:
                    return None
                ln = math.hypot(dirn[0], dirn[1])
                t = ((pnt[0] - a[0]) * dirn[0] + (pnt[1] - a[1]) * dirn[1]) / (ln * ln)
                z = a[2] + (b[2] - a[2]) * t
                return (pnt[0], pnt[1], min(z, self.z_ch(pnt[0], pnt[1])) + 0.05)
            j_start = max(j0 - 1, 0)
            lats = [-B / 2 + B * k / 6.0 for k in range(7)]
            cols = [[ring_pt(rings[j], lt) for lt in lats] for j in range(j_start, len(rings))]
            for a_ in range(len(cols) - 1):
                for k in range(len(lats) - 1):
                    q = [cols[a_][k], cols[a_][k + 1], cols[a_ + 1][k + 1], cols[a_ + 1][k]]
                    if all(x is not None for x in q):
                        es.add(q)
            # exit apron beyond the toe
            last = [cc for cc in cols[-1] if cc is not None]
            if last and p["apron"]:
                rp2 = [x for x in parts if x.level == "SWM-Riprap"]
                rp2 = rp2[0] if rp2 else new("Riprap", "SWM-Riprap", (120, 120, 118), 0.0)
                cen = last[len(last) // 2]
                Lx = 10.0
                pl = []
                for (sl, sn) in ((-1, 0), (1, 0), (1, 1), (-1, 1)):
                    pl.append((cen[0] + d_e[0] * sl * B / 2 + n_e[0] * sn * Lx,
                               cen[1] + d_e[1] * sl * B / 2 + n_e[1] * sn * Lx))
                ztop = cen[2] - 0.05
                rp2.add_plan_prism(pl, ztop - p["apron_t"], ztop)

        # ---------------- forebay berm
        if p["forebay"]:
            fbp = new("Forebay berm", "SWM-Forebay", (130, 128, 120), 0.0)
            xf = self.r["fb_x"]
            h = p["fb_berm_h"]
            s = p["s_bot"] / 100.0
            zf = self.z_out + s * (p["L"] / 2.0 - xf)
            w_in = p["W"] * p["inlet_ratio"]
            wf = w_in + (p["W"] - w_in) * ((xf + p["L"] / 2.0) / p["L"])
            half = wf / 2.0 + p["m_in"] * h
            cw, m = 2.0, 2.0
            loop = [(-cw / 2 - m * h, 0.0), (cw / 2 + m * h, 0.0), (cw / 2, h), (-cw / 2, h)]
            add_extruded_profile(fbp, loop, [loop], (xf, -half, zf), (1.0, 0.0, 0.0), (0.0, 0.0, 1.0), (0.0, 1.0, 0.0), 2 * half)

        # ---------------- water surfaces
        if p["water"]:
            ws = []
            if self.wet:
                ws.append(("Permanent pool", "SWM-Water-PermanentPool", (38, 98, 160), 0.35, p["z_pool"]))
            ws += [("WQ WSEL", "SWM-Water-WQ", (120, 200, 235), 0.55, p["z_wq"]),
                   ("Design storm WSEL", "SWM-Water-Design", (70, 150, 220), 0.6, p["z_des"]),
                   ("100-yr WSEL", "SWM-Water-Q100", (35, 95, 200), 0.65, p["z_100"])]
            for (nm, lv, rgb, tr, z) in ws:
                poly = self.water_poly(z)
                if len(poly) >= 3:
                    wp = new(nm, lv, rgb, tr)
                    wp.elev = z
                    wp.add(poly)

        # ---------------- origin symbol (basin insertion point X0 / Y0, own level)
        org = new("Origin", "SWM-Origin", (230, 0, 230), 0.0)
        add_origin_symbol(org, self.origin_z(), self.origin_size())

        return [pt for pt in parts if pt.faces]

    def origin_size(self):
        """Origin symbol arm length: 8% of the larger basin dimension, 5 to 30 ft."""
        return min(30.0, max(5.0, 0.08 * max(self.p["L"], self.p["W"])))

    def origin_z(self):
        """Symbol elevation: existing ground at the origin, or the basin floor if higher."""
        floor_c = self.z_out + self.p["s_bot"] / 100.0 * self.p["L"] / 2.0
        return max(self.zg(0.0, 0.0), floor_c)

    def _sweep_plain(self, part, rings, closed):
        S = []
        n_v = len(rings[0])
        for i in range(n_v):
            a, b = rings[0][i], rings[0][(i + 1) % n_v]
            n = max(1, int(math.ceil(math.hypot(b[0] - a[0], b[1] - a[1]) / 10.0)))
            for k in range(n):
                S.append((i, k / float(n)))
        grid = [[lerp3(r_[i], r_[(i + 1) % n_v], t) for r_ in rings] for (i, t) in S]
        J = len(rings)
        for s_ in range(len(grid)):
            s2 = (s_ + 1) % len(grid)
            for j in range(J if closed else J - 1):
                j2 = (j + 1) % J
                part.add([grid[s_][j], grid[s2][j], grid[s2][j2], grid[s_][j2]])

    def water_items(self):
        """Per-level item values for the WQ / design / 100-yr water surfaces: each surface carries
        only its own elevation and the calculations for that water surface."""
        p, r = self.p, self.r
        pool = p["z_pool"] if self.wet else self.z_out
        out = {}
        for lv, z, vol, extra in (
                ("SWM-Water-WQ", p["z_wq"], r["V_wq"],
                 {"Drawdown_hr": round(r["drawdown_hr"], 1), "WQOrifice_in": round(p["wq_orifice_in"], 2)}),
                ("SWM-Water-Design", p["z_des"], r["V_des"], {}),
                ("SWM-Water-Q100", p["z_100"], r["V_100"],
                 {"Freeboard_ft": round(self.z_top - p["z_100"], 2), "TopOfEmbankment": round(self.z_top, 2)})):
            a = self.area(z)
            vals = {"Elevation": round(z, 2), "Depth_ft": round(z - pool, 2),
                    "SurfaceArea_sf": round(a, 0), "SurfaceArea_ac": round(a / 43560.0, 3),
                    "Volume_cf": round(vol, 0), "Volume_acft": round(vol / 43560.0, 3)}
            vals.update(extra)
            out[lv] = vals
        if p["trench"]:
            d, bw = float(p["trench_d"]), float(p["trench_bw"])
            cl = self.crest_cl
            n = len(cl)
            length = sum(math.hypot(cl[(i + 1) % n][0] - cl[i][0], cl[(i + 1) % n][1] - cl[i][1]) for i in range(n))
            zb = [min(self.zg(q[0], q[1]), self.z_top) - d for q in cl]
            out["SWM-Cutoff-Trench"] = {
                "Depth_ft": round(d, 2), "BottomWidth_ft": round(bw, 2), "TopWidth_ft": round(bw + 2 * d, 2),
                "SideSlope": "1H:1V", "Length_ft": round(length, 1),
                "BottomElev_min": round(min(zb), 2), "BottomElev_max": round(max(zb), 2),
                "Excavation_cy": round((bw + d) * d * length / 27.0, 0), "MinDepthReq_ft": 4.0,
                "DepthCheck": "PASS" if d >= 4.0 - 1e-6 else "WARN - less than 4 ft",
                "VDOTReference": "VDOT Drainage Manual Ch. 11, Sec. 11.6.4"}
        if p["trash_rack"]:
            if self.circ:
                rk = self.rack
                out["SWM-Trash-Rack"] = {
                    "Standard": "VDOT Std. SWM-DR (circular riser)", "Material": rk["mat"],
                    "RiserID_in": rk["id"], "RiserOD_in": rk["od"], "TopDia_A_in": rk["A"], "FrameDia_B_in": rk["B"],
                    "SkirtHeight_C_in": rk["C"], "OpeningDepth_D_in": rk["D"], "BoltCircle_E_in": rk["E"],
                    "MountingHardware": RACK_HARDWARE,
                    "AccessDoor": "Required - hinged, lockable, min. 2' x 2' clear opening" if rk["door"] else "Not required",
                    "AntiVortexPlate": "Yes" if p["anti_vortex"] else "No",
                    "VDOTReference": "VDOT Std. SWM-DR"}
                if rk["wt"]:
                    out["SWM-Trash-Rack"]["Weight_lb"] = rk["wt"]
            else:
                out["SWM-Trash-Rack"] = {
                    "Standard": "VDOT Std. SWM-1 (rectangular riser) top grate + WQ orifice cage",
                    "AntiVortexPlate": "Yes" if p["anti_vortex"] else "No", "VDOTReference": "VDOT Std. SWM-1"}
        return out

    def item_data(self, basin_id):
        """Basin-wide values written to the 'SWM Basin Element' item type."""
        p = self.p
        return {"BasinID": basin_id, "BasinType": p["basin_type"],
                "BasinFloor": self.z_out, "RiserCrest": p["z_riser"], "WQ_WSEL": p["z_wq"],
                "Design_WSEL": p["z_des"], "Q100_WSEL": p["z_100"], "TopOfEmbankment": self.z_top,
                "Storage100_cf": round(self.r["V_100"], 0),
                "Barrel": '%d in. %s' % (int(round(p["barrel_d_in"])), p["pipe_mat"].split(" (")[0])}

    # ------------------------------------------------------------ plan helpers
    def section_profile(self):
        """Centre-line section along local X (through riser and barrel)."""
        pts_l, pts_r = [], []
        rings = self.grade_rings
        for j, ring in enumerate(rings):
            r_ = self.emid(ring, 1)
            l_ = self.emid(ring, 3)
            if self.tin is not None and j == len(rings) - 1:
                r_ = self._daylight(self.emid(rings[j - 1], 1), r_)
                l_ = self._daylight(self.emid(rings[j - 1], 3), l_)
            pts_r.append((r_[0], r_[2]))
            pts_l.append((l_[0], l_[2]))
        return list(reversed(pts_l)) + pts_r

    # ------------------------------------------------------- proposed contours
    def proposed_contours(self):
        """Slice the finished-grade surface at the contour interval.
        Returns [(z, is_major, [(x, y, z), ...]), ...] in local basin coordinates."""
        p = self.p
        iv = max(float(p["ct_int"]), 0.01)
        maj = iv * max(int(p["ct_major"]), 1)
        tris = []
        for f in self.grade_faces():
            for k in range(1, len(f) - 1):
                tris.append((f[0], f[k], f[k + 1]))
        if not tris:
            return []
        return self._slice_tris(tris, iv, maj)

    def existing_contours(self):
        """Existing-ground contours inside the basin footprint (toe of the embankment / daylight
        line), sampled from the ground TIN. Returns [(z, is_major, pts)] in local coordinates."""
        p = self.p
        iv = max(float(p["ct_int"]), 0.01)
        maj = iv * max(int(p["ct_major"]), 1)
        poly = [(q[0], q[1]) for q in self.toe]
        if len(poly) < 3:
            return []
        xs, ys = [q[0] for q in poly], [q[1] for q in poly]
        x0, x1, y0, y1 = min(xs), max(xs), min(ys), max(ys)
        step = max(1.0, max(x1 - x0, y1 - y0) / 120.0)
        nx, ny = int(math.ceil((x1 - x0) / step)) + 1, int(math.ceil((y1 - y0) / step)) + 1
        gx = [x0 + i * step for i in range(nx + 1)]
        gy = [y0 + j * step for j in range(ny + 1)]
        zz = {}

        def P(i, j):
            q = zz.get((i, j))
            if q is None:
                q = zz[(i, j)] = (gx[i], gy[j], self.zg(gx[i], gy[j]))
            return q
        tris = []
        for i in range(nx):
            for j in range(ny):
                if not point_in_poly(gx[i] + step / 2, gy[j] + step / 2, poly):
                    continue
                a, b, c, d = P(i, j), P(i + 1, j), P(i + 1, j + 1), P(i, j + 1)
                tris.append((a, b, c))
                tris.append((a, c, d))
        if not tris:
            return []
        return self._slice_tris(tris, iv, maj)

    def _slice_tris(self, tris, iv, maj):
        zs = [q[2] for t in tris for q in t]
        k0, k1 = int(math.ceil(min(zs) / iv - 1e-9)), int(math.floor(max(zs) / iv + 1e-9))
        if k1 - k0 > 1000:
            return []
        out = []
        zl = {k: round(k * iv, 6) for k in range(k0, k1 + 1)}
        # single pass over the triangles, bucketing segments by contour level (same order per level)
        bk = {k: [] for k in range(k0, k1 + 1)}
        for t in tris:
            tmn = min(t[0][2], t[1][2], t[2][2])
            tmx = max(t[0][2], t[1][2], t[2][2])
            if tmx <= tmn:
                continue
            for k in range(max(k0, int(math.floor((tmn - 2e-5) / iv))), min(k1, int(math.ceil(tmx / iv))) + 1):
                z = zl[k]
                ze = z + 1e-5      # avoid exact vertex hits (e.g. flat floors on a contour)
                if not (tmn <= ze < tmx):
                    continue
                hit = []
                for a, b in ((0, 1), (1, 2), (2, 0)):
                    A, B = t[a], t[b]
                    if (A[2] > ze) != (B[2] > ze):
                        u = (ze - A[2]) / (B[2] - A[2])
                        hit.append((A[0] + u * (B[0] - A[0]), A[1] + u * (B[1] - A[1]), z))
                if len(hit) == 2 and math.hypot(hit[1][0] - hit[0][0], hit[1][1] - hit[0][1]) > 0.01:
                    bk[k].append(hit)
        for k in range(k0, k1 + 1):
            z = zl[k]
            segs = bk[k]
            is_major = abs(z / maj - round(z / maj)) < 1e-6
            for pl in self._chain(segs):
                if len(pl) >= 2 and sum(math.hypot(pl[i][0] - pl[i - 1][0], pl[i][1] - pl[i - 1][1])
                                        for i in range(1, len(pl))) > 0.5:
                    out.append((z, is_major, pl))
        return out

    @staticmethod
    def _chain(segs, tol=0.005):
        """Join 2-point segments into polylines by matching end points."""
        def key(q):
            return (int(round(q[0] / tol)), int(round(q[1] / tol)))
        adj = {}
        for i, s in enumerate(segs):
            for e in (0, 1):
                adj.setdefault(key(s[e]), []).append((i, e))
        used = [False] * len(segs)

        def extend(line):
            while True:
                kk = key(line[-1])
                nxt = None
                for (j, e) in adj.get(kk, ()):
                    if not used[j]:
                        nxt = (j, e)
                        break
                if nxt is None:
                    return
                j, e = nxt
                used[j] = True
                line.append(segs[j][1 - e])
        lines = []
        for i, s in enumerate(segs):
            if used[i]:
                continue
            used[i] = True
            line = [s[0], s[1]]
            extend(line)
            line.reverse()
            extend(line)
            lines.append(line)
        # join pieces whose ends nearly touch (T-junctions between mesh patches)
        merged = True
        while merged and len(lines) > 1:
            merged = False
            for a in range(len(lines)):
                for b in range(a + 1, len(lines)):
                    la, lb = lines[a], lines[b]
                    for ra, rb in ((False, False), (False, True), (True, False), (True, True)):
                        A = la[::-1] if ra else la
                        B = lb[::-1] if rb else lb
                        if math.hypot(A[-1][0] - B[0][0], A[-1][1] - B[0][1]) < 0.05:
                            lines[a] = A + B[1:]
                            del lines[b]
                            merged = True
                            break
                    if merged:
                        break
                if merged:
                    break
        return lines

    def contour_annotation(self):
        """Contour linework broken at label gaps, plus the labels (cached: the design is fixed once built
        and the plan preview asks for this on every repaint).
        Returns (lines, labels): lines = [(z, major, pts)], labels = [(x, y, z, angle_deg, text, major)]."""
        ca = getattr(self, "_ct_ann", None)
        if ca is None:
            ca = self._ct_ann = self._contour_annotation()
        return ca

    def _contour_annotation(self, cts=None, mode=None, h=None, spacing=None):
        """Break contours at label gaps. Defaults: proposed contours with the Options-tab label settings
        (the plan sheet passes its own contours, text height and spacing)."""
        p = self.p
        cts = self.proposed_contours() if cts is None else cts
        mode = p["ct_label"] if mode is None else mode
        h = max(float(p["ct_text_h"] if h is None else h), 0.01)
        spacing = max(float(p["ct_label_sp"] if spacing is None else spacing), 5.0)
        iv = float(p["ct_int"])
        dec = 0 if abs(iv - round(iv)) < 1e-9 else (1 if abs(iv * 10 - round(iv * 10)) < 1e-9 else 2)
        lines, labels = [], []
        for (z, major, pl) in cts:
            want = mode.startswith("All") or (mode.startswith("Major") and major)
            cum = [0.0]
            for i in range(1, len(pl)):
                cum.append(cum[-1] + math.hypot(pl[i][0] - pl[i - 1][0], pl[i][1] - pl[i - 1][1]))
            L = cum[-1]
            txt = "%.*f" % (dec, z)
            gap = len(txt) * 0.8 * h + 1.0 * h
            if not want or L < 2.5 * gap:
                lines.append((z, major, pl))
                continue
            if L < spacing:
                st = [L / 2.0]
            else:
                n = max(1, int(L // spacing))
                st = [(k + 0.5) * L / n for k in range(n)]
            cuts = []
            for s in st:
                a, b = s - gap / 2.0, s + gap / 2.0
                pa, pb = self._at(pl, cum, a), self._at(pl, cum, b)
                ang = math.degrees(math.atan2(pb[1] - pa[1], pb[0] - pa[0]))
                if ang > 90.0:
                    ang -= 180.0
                elif ang <= -90.0:
                    ang += 180.0
                c = self._at(pl, cum, s)
                labels.append((c[0], c[1], z, ang, txt, major))
                cuts.append((a, b))
            s0 = 0.0
            for (a, b) in cuts:
                piece = self._sub(pl, cum, s0, a)
                if len(piece) >= 2:
                    lines.append((z, major, piece))
                s0 = b
            piece = self._sub(pl, cum, s0, L)
            if len(piece) >= 2:
                lines.append((z, major, piece))
        return lines, labels

    @staticmethod
    def _at(pl, cum, s):
        s = min(max(s, 0.0), cum[-1])
        for i in range(1, len(pl)):
            if cum[i] >= s - 1e-12:
                seg = cum[i] - cum[i - 1]
                t = (s - cum[i - 1]) / seg if seg > 1e-12 else 0.0
                return lerp3(pl[i - 1], pl[i], t)
        return pl[-1]

    @classmethod
    def _sub(cls, pl, cum, a, b):
        if b - a < 1e-6:
            return []
        out = [cls._at(pl, cum, a)]
        out += [pl[i] for i in range(len(pl)) if a < cum[i] < b]
        out.append(cls._at(pl, cum, b))
        return out

    def summary_rows(self):
        p, r = self.p, self.r
        rows = [
            ("Existing ground", ("Contour TIN (%d pts)" % self.tin.n_pts) if self.tin is not None
             else "Planar El. %.2f" % p["z_eg"]),
            ("Top of embankment", "%.2f" % self.z_top),
            ("Required freeboard", "%.1f ft" % r["fb_req"]),
            ("100-yr WSEL", "%.2f" % p["z_100"]),
            ("Auxiliary spillway crest", ("%.2f" % self.z_sp) if self.z_sp is not None else "none"),
            ("Auxiliary spillway width", ("%.1f ft (req. %.1f)" % (r["es_B"], r["es_L_req"])) if self.z_sp is not None else "-"),
            ("Riser crest (SWM-DR)" if self.circ else "Riser crest (SWM-1)", "%.2f" % p["z_riser"]),
            ("Riser inside", ('%d in. I.D. / %d in. O.D. circular, wall %.2f ft' % (self.rack["id"], self.rack["od"], self.riser_t))
             if self.circ else "%.1f x %.1f ft, wall %.2f ft" % (self.riser_li, self.riser_wi, self.riser_t)),
            ("Barrel", "%d in. RCP, wall %.2f in., L = %.1f ft @ %.2f%%" % (p["barrel_d_in"], self.tw * 12, r["barrel_L"], p["barrel_s"])),
            ("Barrel inverts", "in %.2f / out %.2f" % (p["inv_in"], self.inv_out)),
            ("Principal capacity @Q100", "%.1f cfs" % r["Qp"]),
            ("Embankment height", "%.1f ft" % r.get("dam_H", 0.0)),
            ("Corner radius", ("floor %.1f ft / top inside %.1f ft / crest outside %.1f ft" %
                               (r["corner_r"], r["corner_r"] + p["m_in"] * (self.z_top - self.z_out),
                                r["corner_r"] + p["m_in"] * (self.z_top - self.z_out) + p["top_w"]))
             if r["corner_r"] > 0 else "sharp (0)"),
            ("WQ volume", "%.0f cf" % r["V_wq"]),
            ("Design-storm volume", "%.0f cf" % r["V_des"]),
            ("100-yr volume", "%.0f cf (%.2f ac-ft)" % (r["V_100"], r["V_100"] / 43560.0)),
            ("WQ drawdown", "%.1f hr" % r["drawdown_hr"]),
            ("Excavation (cut)", "%.0f CY" % r["cut_cy"]),
            ("Embankment (fill)", "%.0f CY" % r["fill_cy"]),
        ]
        if p["seepage"].startswith("Anti"):
            rows.append(("Anti-seep collars", "%d @ %.1f ft projection" % (r["n_collars"], p["collar_p"])))
        if p["trash_rack"] and self.circ:
            rk = self.rack
            rows.append(("Trash rack (SWM-DR)", '%s: A %g", B %g", C %g", D %g", E %g"%s' %
                         (rk["mat"], rk["A"], rk["B"], rk["C"], rk["D"], rk["E"], (", %d lb" % rk["wt"]) if rk["wt"] else "")))
            rows.append(("Rack mounting", '8 - 1/2" x 6" adhesive bolts on E'))
            rows.append(("Rack access door", "Req'd, lockable 2' x 2' min." if rk["door"] else "Not required"))
        if p["anti_vortex"]:
            rows.append(("Anti-vortex plate", "Provided (on top of riser)"))
        if p["forebay"]:
            rows.append(("Forebay", "%.0f ft long, %.0f cf" % (r["fb_L"], r["fb_V"])))
        if "apron_L" in r:
            rows.append(("Outlet riprap apron", "La = %.1f ft" % r["apron_L"]))
        return rows


# ==========================================================================
#  PDF design report: detailed calculations (formula + substituted values),
#  dimensions and HTML layout. Formulas are HTML (entities / sub / sup) so the
#  VBA edition can produce byte-identical text.
# ==========================================================================
def _f(x, nd=2):
    return "%.*f" % (nd, x)


def calc_details(d):
    """Returns [(section title, reference, [(item, formula, value)])]."""
    p, r = d.p, d.r
    z100 = p["z_100"]
    S = []

    # 1 -------- freeboard / top of embankment
    fb = r["fb_req"]
    rows = [("100-yr WSEL", "Z<sub>100</sub> (routed, input)", _f(z100)),
            ("Required freeboard", ("FB = %s ft min. (auxiliary spillway provided)" % _f(p["fb_es"], 1)) if p["es"]
             else ("FB = %s ft min. (no auxiliary spillway)" % _f(p["fb_noes"], 1)), "%s ft" % _f(fb, 1))]
    if p["z_top_override"] > 0:
        rows.append(("Top of embankment", "Z<sub>top</sub> = user override", _f(d.z_top)))
    else:
        rows.append(("Top of embankment", "Z<sub>top</sub> = ceil[(Z<sub>100</sub> + FB) &times; 10] / 10 = ceil[(%s + %s) &times; 10] / 10"
                     % (_f(z100), _f(fb, 1)), _f(d.z_top)))
    rows.append(("Freeboard provided", "Z<sub>top</sub> &minus; Z<sub>100</sub> = %s &minus; %s" % (_f(d.z_top), _f(z100)),
                 "%s ft" % _f(d.z_top - z100)))
    rows.append(("Basin depth", "Z<sub>top</sub> &minus; Z<sub>floor</sub> = %s &minus; %s" % (_f(d.z_top), _f(d.z_out)),
                 "%s ft" % _f(d.z_top - d.z_out)))
    rows.append(("Embankment height", "Z<sub>top</sub> &minus; lowest fill toe / outlet ground", "%s ft" % _f(r.get("dam_H", 0.0), 1)))
    S.append(("1. Freeboard and top of embankment", REF_MANUAL + " Sec. 11.6.6", rows))

    # 2 -------- principal spillway capacity at Q100
    h_w = max(0.0, z100 - p["z_riser"])
    li, wi = d.riser_li, d.riser_wi
    if d.circ:
        P, A_top = math.pi * li, math.pi * li * li / 4.0
        fP = "P = &pi; D<sub>r</sub> = &pi; &times; %s" % _f(li)
        fA = "A = &pi; D<sub>r</sub><sup>2</sup> / 4 = &pi; &times; %s<sup>2</sup> / 4" % _f(li)
    else:
        P, A_top = 2.0 * (li + wi), li * wi
        fP = "P = 2(L + W) = 2(%s + %s)" % (_f(li), _f(wi))
        fA = "A = L &times; W = %s &times; %s" % (_f(li), _f(wi))
    D = p["barrel_d_in"] / 12.0
    Ab = math.pi * D * D / 4.0
    n = 0.013
    Kp = 5087.0 * n * n / (p["barrel_d_in"] ** (4.0 / 3.0))
    Hb = max(0.0, z100 - (d.inv_out + D / 2.0))
    Lb = r["barrel_L"]
    ctl = min((r["Qp_weir"], "riser weir"), (r["Qp_orif"], "riser orifice"), (r["Qp_barrel"], "barrel (full flow)"))[1]
    rows = [("Riser crest", "Z<sub>riser</sub> (input)", _f(p["z_riser"])),
            ("Head on riser crest", "h = Z<sub>100</sub> &minus; Z<sub>riser</sub> = %s &minus; %s" % (_f(z100), _f(p["z_riser"])), "%s ft" % _f(h_w)),
            ("Riser weir length", fP, "%s ft" % _f(P)),
            ("Riser top area", fA, "%s sf" % _f(A_top)),
            ("Weir flow", "Q<sub>w</sub> = C P h<sup>1.5</sup> = 3.0 &times; %s &times; %s<sup>1.5</sup>" % (_f(P), _f(h_w)), "%s cfs" % _f(r["Qp_weir"], 1)),
            ("Orifice flow", "Q<sub>o</sub> = C A &radic;(2gh) = 0.6 &times; %s &times; &radic;(2 &times; 32.2 &times; %s)" % (_f(A_top), _f(h_w)),
             "%s cfs" % _f(r["Qp_orif"], 1)),
            ("Barrel area", "A<sub>b</sub> = &pi; D<sup>2</sup> / 4 = &pi; &times; %s<sup>2</sup> / 4  (%d in. RCP)" % (_f(D, 3), p["barrel_d_in"]),
             "%s sf" % _f(Ab)),
            ("Barrel friction coefficient", "K<sub>p</sub> = 5087 n<sup>2</sup> / d<sup>4/3</sup> = 5087 &times; 0.013<sup>2</sup> / %d<sup>4/3</sup>" % p["barrel_d_in"],
             _f(Kp, 4)),
            ("Barrel head", "H = Z<sub>100</sub> &minus; (inv<sub>out</sub> + D/2) = %s &minus; (%s + %s)" % (_f(z100), _f(d.inv_out), _f(D / 2.0, 3)),
             "%s ft" % _f(Hb)),
            ("Barrel (pipe) flow", "Q<sub>b</sub> = A<sub>b</sub> &radic;[2gH / (1 + K<sub>e</sub> + K<sub>b</sub> + K<sub>p</sub>L)], K<sub>e</sub> = 0.5, K<sub>b</sub> = 1.0, L = %s ft"
             % _f(Lb, 1), "%s cfs" % _f(r["Qp_barrel"], 1)),
            ("Principal spillway capacity", "Q<sub>p</sub> = min(Q<sub>w</sub>, Q<sub>o</sub>, Q<sub>b</sub>) &rarr; %s controls" % ctl,
             "%s cfs" % _f(r["Qp"], 1))]
    S.append(("2. Principal spillway (riser and barrel) at the 100-yr WSEL", REF_MANUAL + " Sec. 11.6.7", rows))

    # 3 -------- auxiliary (emergency) spillway
    q100 = p["q100"]
    if d.z_sp is not None:
        h = r["es_h"]
        q_req = q100 if p["es_full_q100"] else max(0.0, q100 - r["Qp"])
        rows = [("Crest elevation", "Z<sub>sp</sub> = user override" if p["z_es_override"] > 0 else
                 "Z<sub>sp</sub> = Z<sub>design</sub> + 1.0 = %s + 1.0" % _f(p["z_des"]), _f(d.z_sp)),
                ("Head at Q100", "h = Z<sub>100</sub> &minus; Z<sub>sp</sub> = %s &minus; %s" % (_f(z100), _f(d.z_sp)), "%s ft" % _f(h)),
                ("Design flow", "Q = Q<sub>100</sub> (full 100-yr flow)" if p["es_full_q100"] else
                 "Q = Q<sub>100</sub> &minus; Q<sub>p</sub> = %s &minus; %s" % (_f(q100, 1), _f(r["Qp"], 1)), "%s cfs" % _f(q_req, 1)),
                ("Required crest length", ("L = Q / (C h<sup>1.5</sup>) = %s / (2.6 &times; %s<sup>1.5</sup>)" % (_f(q_req, 1), _f(h)))
                 if math.isfinite(r["es_L_req"]) else "h &le; 0.05 ft &rarr; spillway cannot pass flow",
                 ("%s ft" % _f(r["es_L_req"], 1)) if math.isfinite(r["es_L_req"]) else "n/a"),
                ("Bottom width provided", "B = user override" if p["es_w_override"] > 0 else
                 "B = max(%s ft min., ceil(L))" % _f(p["es_min_w"], 1), "%s ft" % _f(r["es_B"], 1)),
                ("Auxiliary spillway capacity", "Q<sub>es</sub> = 2.6 B h<sup>1.5</sup> = 2.6 &times; %s &times; %s<sup>1.5</sup>" % (_f(r["es_B"], 1), _f(h)),
                 "%s cfs" % _f(r["Qes"], 1)),
                ("Combined capacity", "Q<sub>p</sub> + Q<sub>es</sub> = %s + %s vs Q<sub>100</sub> = %s" % (_f(r["Qp"], 1), _f(r["Qes"], 1), _f(q100, 1)),
                 "%s cfs" % _f(r["Qp"] + r["Qes"], 1))]
    else:
        rows = [("Auxiliary spillway", "None provided &rarr; principal spillway must pass Q<sub>100</sub>", "-"),
                ("Principal vs Q100", "Q<sub>p</sub> = %s vs Q<sub>100</sub> = %s" % (_f(r["Qp"], 1), _f(q100, 1)), "%s cfs" % _f(r["Qp"], 1))]
    S.append(("3. Auxiliary spillway (broad-crested weir, C = 2.6)", REF_MANUAL + " Sec. 11.6.7", rows))

    # 4 -------- storage
    rows = [("Method", "V(z) = &Sigma; &frac12;[A(z<sub>i</sub>) + A(z<sub>i+1</sub>)] &Delta;z, &Delta;z &le; 0.05 ft, from floor El. %s" % _f(d.z_out), "-")]
    if d.wet:
        rows.append(("Permanent pool", "V(Z<sub>pool</sub> = %s)" % _f(p["z_pool"]), "%s cf" % _f(r["V_pool"], 0)))
    less = " &minus; V<sub>pool</sub>" if d.wet else ""
    for nm, k, zk in (("Water quality volume", "V_wq", "z_wq"), ("Design-storm volume", "V_des", "z_des"), ("100-yr volume", "V_100", "z_100")):
        rows.append((nm, "V(%s)%s" % (_f(p[zk]), less), "%s cf (%s ac-ft)" % (_f(r[k], 0), _f(r[k] / 43560.0, 3))))
    S.append(("4. Stage-storage volumes", REF_MANUAL + " Sec. 11.4", rows))

    # 5 -------- WQ drawdown
    do = p["wq_orifice_in"] / 12.0
    Ao = math.pi * do * do / 4.0
    zc = r["orifice_inv"] + do / 2.0
    rows = [("WQ orifice", "d = %s in.; A<sub>o</sub> = &pi; d<sup>2</sup> / 4" % _f(p["wq_orifice_in"], 1), "%s sf" % _f(Ao, 4)),
            ("Orifice centroid", "z<sub>c</sub> = invert + d/2 = %s + %s" % (_f(r["orifice_inv"]), _f(do / 2.0, 3)), _f(zc)),
            ("Orifice discharge", "Q(z) = 0.6 A<sub>o</sub> &radic;[2g(z &minus; z<sub>c</sub>)]", "-"),
            ("WQ drawdown time", "t = &Sigma; A(z) &Delta;z / Q(z) from Z<sub>WQ</sub> = %s to z<sub>c</sub>, &Delta;z = 0.02 ft" % _f(p["z_wq"]),
             "%s hr" % _f(r["drawdown_hr"], 1))]
    S.append(("5. Water quality drawdown", REF_MANUAL + " Sec. 11.6.8", rows))

    # 6 -------- seepage control
    y = max(0.0, z100 - p["inv_in"])
    s = p["barrel_s"] / 100.0
    rows = [("Depth of water at riser", "y = Z<sub>100</sub> &minus; inv<sub>in</sub> = %s &minus; %s" % (_f(z100), _f(p["inv_in"])), "%s ft" % _f(y)),
            ("Seepage length", "L<sub>s</sub> = y(z + 4)[1 + S / (0.25 &minus; S)] = %s(%s + 4)[1 + %s / (0.25 &minus; %s)]"
             % (_f(y), _f(p["m_in"], 1), _f(s, 4), _f(s, 4)), "%s ft" % _f(r["Ls"], 1)),
            ("Collars required", "n = ceil[0.15 L<sub>s</sub> / (2 p)], p = %s ft projection" % _f(p["collar_p"], 1), "%d" % r["n_collars_req"]),
            ("Collars provided", "user count" if p["n_collars"] > 0 else "= required", "%d" % r["n_collars"])]
    S.append(("6. Anti-seep collars (15% seepage-length increase)", "VESCH Std. 3.14 / " + REF_MANUAL, rows))

    # 7 -------- forebay
    if r.get("fb_on"):
        rows = [("Target volume", "V<sub>fb</sub> = 0.10 V<sub>design</sub> = 0.10 &times; %s" % _f(max(r["V_des"], 0.0), 0), "%s cf" % _f(r["fb_target"], 0)),
                ("Forebay length", "L<sub>f</sub> = V / (w<sub>in</sub> h) limited to 10 ft &le; L<sub>f</sub> &le; L/3, h = %s ft" % _f(p["fb_berm_h"], 1),
                 "%s ft" % _f(r["fb_L"], 1)),
                ("Forebay volume", "V = L<sub>f</sub> &times; avg. width &times; h", "%s cf" % _f(r["fb_V"], 0))]
        S.append(("%d. Sediment forebay" % (len(S) + 1), REF_MANUAL + " Sec. 11.6.5", rows))

    # 8 -------- riser flotation
    lo, wo = r["riser_outer"]
    bl, bw = lo + 2 * p["base_proj"], wo + 2 * p["base_proj"]
    h_wall = p["z_riser"] - p["inv_in"]
    fa = math.pi / 4.0 if d.circ else 1.0
    v_walls = fa * (lo * wo - li * wi) * h_wall
    v_base = bl * bw * p["base_t"]
    h_sub = max(0.0, min(z100, p["z_riser"]) - p["inv_in"])
    wgt = 150.0 * (v_walls + v_base)
    upl = 62.4 * (fa * lo * wo * h_sub + v_base)
    rows = [("Concrete volume", "walls %s cf (h = %s ft) + base %s &times; %s &times; %s ft" % (_f(v_walls, 1), _f(h_wall), _f(bl), _f(bw), _f(p["base_t"])),
             "%s cf" % _f(v_walls + v_base, 1)),
            ("Riser weight", "W = 150 pcf &times; V<sub>conc</sub>", "%s lb" % _f(wgt, 0)),
            ("Buoyant uplift", "U = 62.4 pcf &times; (A<sub>outer</sub> h<sub>sub</sub> + V<sub>base</sub>), h<sub>sub</sub> = %s ft" % _f(h_sub), "%s lb" % _f(upl, 0)),
            ("Factor of safety", "FS = W / U (1.25 min. recommended)", _f(r["buoy_fs"]))]
    S.append(("%d. Riser flotation" % (len(S) + 1), REF_MANUAL + " Sec. 11.6.7", rows))

    # 9 -------- outlet protection / barrel
    rows = [("Barrel length", "L = &radic;[L<sub>h</sub><sup>2</sup> + (inv<sub>in</sub> &minus; inv<sub>out</sub>)<sup>2</sup>]", "%s ft" % _f(Lb, 1)),
            ("Outlet invert", "inv<sub>out</sub> = inv<sub>in</sub> &minus; S L<sub>h</sub> = %s &minus; %s%%" % (_f(p["inv_in"]), _f(p["barrel_s"])), _f(d.inv_out)),
            ("Pipe wall", "ASTM C76 Wall B: t = D(ft) + 1 in.", "%s in." % _f(d.tw * 12.0, 2))]
    if p["apron"]:
        Q = max(r["Qp"], 1.0)
        La = max(1.8 * Q / D ** 1.5 + 7.0 * D, 10.0)
        rows.append(("Riprap apron length", "L<sub>a</sub> = max[1.8 Q / D<sup>1.5</sup> + 7 D, 10] = 1.8 &times; %s / %s<sup>1.5</sup> + 7 &times; %s"
                     % (_f(Q, 1), _f(D, 3), _f(D, 3)), "%s ft" % _f(La, 1)))
        rows.append(("Apron width", "W<sub>1</sub> = 3D at pipe, W<sub>2</sub> = 3D + L<sub>a</sub> at end", "%s / %s ft" % (_f(3 * D, 1), _f(3 * D + La, 1))))
    S.append(("%d. Barrel and outlet protection" % (len(S) + 1), "VESCH Std. 3.18 (min. tailwater)", rows))

    # 10 ------- earthwork
    rows = [("Excavation (cut)", "&int; max(EG &minus; FG, 0) dA over the graded surface / 27", "%s CY" % _f(r["cut_cy"], 0)),
            ("Embankment (fill)", "&int; max(FG &minus; EG, 0) dA over the graded surface / 27", "%s CY" % _f(r["fill_cy"], 0)),
            ("Net", "cut &minus; fill", "%s CY" % _f(r["cut_cy"] - r["fill_cy"], 0))]
    S.append(("%d. Earthwork" % (len(S) + 1), "Concept quantities", rows))
    return S


DIM_RINGS = (("Bottom (floor)", "R0"), ("Top of emb. (inside)", "R_top_in"),
             ("Crest (outside)", "crest_out"), ("Overall (outside toe)", "toe"))


def report_dim_rows(d):
    """Dimensions tab rows as text: [(label, length, width)]."""
    def bb(pts):
        xs = [q[0] for q in pts]
        ys = [q[1] for q in pts]
        return min(xs), min(ys), max(xs), max(ys)
    rows = []
    for name, attr in DIM_RINGS:
        x0, y0, x1, y1 = bb(getattr(d, attr))
        rows.append((name, "%.1f" % (x1 - x0), "%.1f" % (y1 - y0)))
    rows.append(("Top width (crest berm)", "", "%.1f" % d.p["top_w"]))
    if d.has_bench:
        rows.append(("Bench width", "", "%.1f" % d.p["bench_w"]))
        rows.append(("Bench elevation", "", "%.2f" % d.z_bench))
    rf = float(d.r.get("corner_r", 0.0) or 0.0)
    if rf > 0.05 or d.p["corner_r"] > 0:
        rows.append(("Corner R - floor", "R %.1f" % rf, ""))
        rows.append(("Corner R - top of emb.", "R %.1f" % (rf + d.p["m_in"] * (d.z_top - d.z_out)), ""))
    rows.append(("Depth (floor to top)", "", "%.2f" % (d.z_top - d.z_out)))
    return rows


def _esc(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


REPORT_CSS = (
    "@page{size:letter landscape;margin:0.45in}"
    "*{box-sizing:border-box}body{font-family:'Segoe UI',Arial,sans-serif;font-size:9pt;color:#1F2328;margin:0}"
    ".hdr{display:flex;align-items:center;border-bottom:3px solid #E87722;padding-bottom:6px;margin-bottom:8px}"
    ".hdr img{height:44px;margin-right:14px}.hdr .t{flex:1}.hdr h1{margin:0;font-size:17pt;color:#003865}"
    ".hdr .s{color:#57606A;font-size:8.5pt}.hdr .r{text-align:right;color:#57606A;font-size:8pt}"
    "h2{font-size:11.5pt;color:#003865;border-bottom:1.5px solid #C9D4E0;padding-bottom:2px;margin:10px 0 6px}"
    "h3{font-size:9.5pt;color:#003865;margin:8px 0 3px}h3 span{color:#7D8792;font-weight:400;font-size:8pt;margin-left:8px}"
    ".tiles{display:flex;gap:6px;margin:4px 0 8px}.tile{flex:1;background:#F4F7FB;border:1px solid #C9D4E0;border-top:3px solid #003865;padding:4px 8px}"
    ".tile .k{font-size:7pt;color:#57606A;text-transform:uppercase;font-weight:600}.tile .v{font-size:13pt;font-weight:700;color:#003865}"
    ".cnt{display:inline-block;padding:1px 7px;border-radius:9px;font-weight:700;font-size:8pt;margin-left:4px;color:#fff}"
    "table{border-collapse:collapse;width:100%;margin-bottom:6px;page-break-inside:auto}tr{page-break-inside:avoid}"
    "th,td{border:1px solid #D0D7DE;padding:2px 6px;text-align:left;vertical-align:top}"
    "th{background:#003865;color:#fff;font-weight:600}tr:nth-child(even) td{background:#F8FAFC}"
    "td.n{text-align:right;white-space:nowrap}td.v{white-space:nowrap;font-weight:600;text-align:right}"
    ".PASS{color:#1A7F37;font-weight:700}.WARN{color:#B57600;font-weight:700}.FAIL{color:#CF222E;font-weight:700}.INFO{color:#0969DA;font-weight:700}.fix{margin-top:3px;color:#57606A;font-size:92%}"
    "tr.mk td{background:#FFF4E8!important;font-weight:600}"
    ".fig{text-align:center;page-break-inside:avoid}.fig img{max-width:100%;max-height:6.2in;border:1px solid #C9D4E0}"
    ".cap{font-size:8pt;color:#57606A;margin-top:2px}.pb{page-break-before:always}"
    ".cols{display:flex;gap:12px}.cols>div{flex:1;min-width:0}"
    ".foot{margin-top:10px;font-size:7.5pt;color:#7D8792;border-top:1px solid #C9D4E0;padding-top:4px}"
    ".pw{position:relative;display:inline-block;max-width:100%}.pw img{display:block}"
    ".na{position:absolute;top:6px;right:6px;width:0.62in;height:0.62in}")


def _fmt_rot(rot):
    s = ("%.2f" % float(rot)).rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


def report_north_svg(rot):
    """North arrow for the report plan figure. The plan is drawn in local basin axes (+X right, +Y up)
    with local +X turned rot degrees CCW from east, so true north is 'up' turned rot degrees clockwise."""
    a = math.radians(float(rot))
    dx, dy = math.sin(a), -math.cos(a)
    px, py = -dy, dx

    def P(t, w=0.0):
        return "%.2f,%.2f" % (dx * t + px * w, dy * t + py * w)
    return ("<svg class='na' viewBox='-30 -30 60 60' xmlns='http://www.w3.org/2000/svg'>"
            "<circle r='29' fill='#FFFFFF' fill-opacity='0.85' stroke='#C9D4E0' stroke-width='1'/>"
            "<circle r='17' fill='none' stroke='#57606A' stroke-width='0.8'/>"
            "<polygon points='%s %s %s' fill='#1F2328' stroke='#1F2328' stroke-width='0.8' stroke-linejoin='round'/>"
            "<polygon points='%s %s %s' fill='#FFFFFF' stroke='#1F2328' stroke-width='0.8' stroke-linejoin='round'/>"
            "<text x='%.2f' y='%.2f' text-anchor='middle' dominant-baseline='central' font-family='Segoe UI,Arial,sans-serif' "
            "font-size='10' font-weight='700' fill='#1F2328'>N</text></svg>"
            % (P(15), P(-11, 7), P(-5), P(15), P(-11, -7), P(-5), dx * 23.5, dy * 23.5))


def report_html(d, img_plan, img_sect, img_tbl, gen_time):
    """Complete report page. img_* are image URLs (relative file names)."""
    p, r = d.p, d.r
    E = _esc
    cnt = [(s, sum(1 for c in d.checks if c[0] == s)) for s in (PASS, WARN, FAIL, INFO)]
    ccol = {PASS: "#1A7F37", WARN: "#B57600", FAIL: "#CF222E", INFO: "#0969DA"}
    h = ["<!DOCTYPE html><html><head><meta charset='utf-8'><title>%s</title><style>%s</style></head><body>" % (E(APP_TITLE), REPORT_CSS)]
    hdr = ("<div class='hdr'><img src='data:image/png;base64,%s'><div class='t'><h1>VDOT Permanent SWM Basin &mdash; Design Report</h1>"
           "<div class='s'>%s &middot; %s</div></div><div class='r'>Generated %s<br>Prepared by %s<br>Software created by %s &middot; build %s</div></div>"
           % ("".join(VDOT_LOGO_PNG_B64), E(p["basin_type"]), E(REF_MANUAL), gen_time, E(current_login()), E(APP_AUTHOR), BUILD_DATE))
    h.append(hdr)
    tiles = (("Top of embankment", "El. %.2f" % d.z_top), ("100-yr WSEL", "El. %.2f" % p["z_100"]),
             ("Freeboard", "%.2f ft" % (d.z_top - p["z_100"])), ("100-yr storage", "%.2f ac-ft" % (r["V_100"] / 43560.0)),
             ("WQ drawdown", "%.1f hr" % r["drawdown_hr"]), ("Cut / fill", "%.0f / %.0f CY" % (r["cut_cy"], r["fill_cy"])))
    h.append("<div class='tiles'>" + "".join("<div class='tile'><div class='k'>%s</div><div class='v'>%s</div></div>" % (k, v) for k, v in tiles) + "</div>")
    h.append("<h2>Compliance status " + "".join("<span class='cnt' style='background:%s'>%d %s</span>" % (ccol[s], n, s) for s, n in cnt) + "</h2>")

    # page 1: plan with dimensions + dimensions / summary
    h.append("<div class='fig'><div class='pw'><img src='%s' style='max-height:5.2in'>%s</div><div class='cap'>Figure 1 &ndash; Plan view with overall, top-of-embankment and bottom dimensions "
             "(north up; dimensions along the basin axes, flow axis rotated %s&deg; counter-clockwise from east)</div></div>"
             % (img_plan, report_north_svg(0.0), _fmt_rot(p["rotation"])))
    h.append("<div class='pb'></div><div class='fig'><img src='%s'><div class='cap'>Figure 2 &ndash; Section along the basin axis through the "
             "riser and barrel (vertical exaggeration)</div></div>" % img_sect)
    h.append("<div class='cols'><div><h2>Dimensions</h2><table><tr><th>Dimension</th><th>Length (ft)</th><th>Width (ft)</th></tr>")
    for a, b, c in report_dim_rows(d):
        h.append("<tr><td>%s</td><td class='n'>%s</td><td class='n'>%s</td></tr>" % (E(a), b, c))
    h.append("</table></div><div><h2>Design summary</h2><table><tr><th>Parameter</th><th>Value</th></tr>")
    for a, b in d.summary_rows():
        h.append("<tr><td>%s</td><td>%s</td></tr>" % (E(a), E(b)))
    h.append("</table></div></div>")

    # detailed calculations
    h.append("<div class='pb'></div><h2>Detailed calculations</h2>")
    for title, ref, rows in calc_details(d):
        h.append("<h3>%s<span>%s</span></h3><table><tr><th style='width:22%%'>Item</th><th>Calculation</th><th style='width:15%%'>Result</th></tr>"
                 % (title, E(ref)))
        for a, fml, v in rows:
            h.append("<tr><td>%s</td><td>%s</td><td class='v'>%s</td></tr>" % (E(a), fml, v))
        h.append("</table>")

    # compliance
    h.append("<div class='pb'></div><h2>VDOT compliance checks</h2><table><tr><th style='width:7%'>Status</th><th style='width:22%'>Criterion</th>"
             "<th>Result</th><th style='width:16%'>Reference</th></tr>")
    for s, t, de, rf in d.checks:
        adv = check_advice(t, s)
        h.append("<tr><td class='%s'>%s</td><td>%s</td><td>%s%s</td><td>%s</td></tr>" % (
            s, s, E(t), E(de), ("<div class='fix'><b>How to fix:</b> %s</div>" % E(adv)) if adv else "", E(rf)))
    h.append("</table>")

    # stage-storage
    marks = {round(p["z_wq"], 3): "WQ", round(p["z_des"], 3): "Design", round(p["z_100"], 3): "Q100", round(d.z_top, 3): "Top"}
    if d.z_sp is not None:
        marks.setdefault(round(d.z_sp, 3), "Aux. spillway")
    h.append("<h2>Stage &ndash; storage</h2><table><tr><th>Elevation (ft)</th><th>Level</th><th>Area (sf)</th><th>Storage (cf)</th><th>Storage (ac-ft)</th></tr>")
    for z, a, v in r["stage_storage"]:
        mk = marks.get(round(z, 3), "")
        h.append("<tr%s><td class='n'>%.2f</td><td>%s</td><td class='n'>%.0f</td><td class='n'>%.0f</td><td class='n'>%.3f</td></tr>"
                 % (" class='mk'" if mk else "", z, mk, a, v, v / 43560.0))
    h.append("</table>")

    # calc table figure
    h.append("<div class='pb'></div><div class='fig'><img src='%s' style='max-height:7.0in'><div class='cap'>Figure 3 &ndash; Calculation table "
             "as placed in the drawing</div></div>" % img_tbl)

    # inputs
    h.append("<div class='pb'></div><h2>Design inputs</h2><table><tr><th>Key</th><th>Value</th><th>Key</th><th>Value</th></tr>")
    ks = sorted(p)
    half = (len(ks) + 1) // 2
    for i in range(half):
        a = ks[i]
        b = ks[i + half] if i + half < len(ks) else None
        h.append("<tr><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>" %
                 (E(a), E(p[a]), E(b) if b else "", E(p[b]) if b else ""))
    h.append("</table><div class='foot'>Concept-level design aid. Final design requires reservoir routing, seepage / slope-stability analysis, "
             "structural design and approval by VDOT / DEQ. %s &middot; %s</div></body></html>" % (E(APP_TITLE), E(REF_MANUAL)))
    return "".join(h)


def find_pdf_browser():
    import os
    for base in (os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), os.environ.get("ProgramFiles", r"C:\Program Files"),
                 os.environ.get("LOCALAPPDATA", "")):
        for rel in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
            fp = os.path.join(base, rel) if base else ""
            if fp and os.path.isfile(fp):
                return fp
    return None


def html_to_pdf(html_path, pdf_path):
    """Print an HTML file to PDF with headless Edge / Chrome. Returns True on success."""
    import os
    import subprocess
    exe = find_pdf_browser()
    if not exe:
        return False
    if os.path.isfile(pdf_path):
        os.remove(pdf_path)
    import tempfile
    prof = os.path.join(tempfile.gettempdir(), "swm_edge_profile")
    url = "file:///" + os.path.abspath(html_path).replace("\\", "/")
    cmd = [exe, "--headless", "--disable-gpu", "--no-first-run", "--no-default-browser-check",
           "--disable-extensions", "--disable-sync", "--user-data-dir=" + prof,
           "--no-pdf-header-footer", "--print-to-pdf-no-header", "--print-to-pdf=" + pdf_path, url]
    import time
    try:
        pr = subprocess.Popen(cmd, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                              stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        return False
    # Edge occasionally lingers after writing the PDF - finish as soon as the file is complete.
    t_end, last, stable = time.time() + 120, -1, 0
    while time.time() < t_end:
        if pr.poll() is not None:
            break
        sz = os.path.getsize(pdf_path) if os.path.isfile(pdf_path) else -1
        stable = stable + 1 if (sz > 1000 and sz == last) else 0
        last = sz
        if stable >= 4:
            break
        time.sleep(0.25)
    if pr.poll() is None:
        try:
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(pr.pid)], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15)
        except Exception:
            pass
    return os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 1000


# ==========================================================================
#  Calculation table (drawn as filled shapes + lines + text, not a native
#  TextTable - native TextTables have crashed MicroStation 2026 from Python)
#  Layout units are multiples of the table text height; x right, y DOWN.
# ==========================================================================
TBL_LEVEL = "SWM-Calc-Table"
TBL = {
    "navy": (0, 56, 101), "accent": (232, 119, 34), "ink": (31, 35, 40), "muted": (87, 96, 106),
    "faint": (125, 135, 146), "rule": (216, 222, 229), "edge": (176, 188, 202), "band": (229, 237, 246),
    "head": (242, 245, 249), "zebra": (248, 250, 252), "white": (255, 255, 255), "sub": (196, 218, 238),
    "tile": (244, 247, 251), "text": (0, 0, 0),
}
TBL_STATUS = {PASS: (26, 127, 55), WARN: (181, 118, 0), FAIL: (207, 34, 46), INFO: (9, 105, 218)}
TBL_CW = 0.66          # average character width / text height (TrueType, conservative)


def tbl_wrap(txt, width, size):
    maxch = max(4, int(width / (TBL_CW * size)))
    lines, cur = [], ""
    for w in str(txt).split():
        while len(w) > maxch:
            if cur:
                lines.append(cur)
                cur = ""
            lines.append(w[:maxch])
            w = w[maxch:]
        if not cur:
            cur = w
        elif len(cur) + 1 + len(w) <= maxch:
            cur += " " + w
        else:
            lines.append(cur)
            cur = w
    if cur or not lines:
        lines.append(cur)
    return lines


class TableLayout(object):
    """Collects table primitives: rect (filled/outlined, optional round corners), line, text."""

    def __init__(self):
        self.rects, self.lines, self.texts = [], [], []

    def rect(self, x0, y0, x1, y1, fill=None, edge=None, r=0.0, layer=0):
        self.rects.append((layer, len(self.rects), x0, y0, x1, y1, fill, edge, r))

    def line(self, x0, y0, x1, y1, rgb, weight=0):
        self.lines.append((x0, y0, x1, y1, rgb, weight))

    def text(self, x, y, s, size, rgb, just="L", bold=False):
        if str(s).strip():
            self.texts.append((x, y, str(s), size, rgb, just, bold))

    def prims(self):
        out = [("rect",) + r[2:] for r in sorted(self.rects, key=lambda r: (r[0], r[1]))]
        out += [("line",) + l for l in self.lines]
        out += [("text",) + t for t in self.texts]
        return out


def round_rect_pts(x0, y0, x1, y1, r, nseg=5):
    r = max(0.0, min(r, 0.5 * (x1 - x0), 0.5 * (y1 - y0)))
    if r <= 1e-9:
        return [(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)]
    pts = []
    for (cx, cy, a0) in ((x1 - r, y0 + r, -90.0), (x1 - r, y1 - r, 0.0), (x0 + r, y1 - r, 90.0), (x0 + r, y0 + r, 180.0)):
        for i in range(nseg + 1):
            a = math.radians(a0 + 90.0 * i / nseg)
            pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    pts.append(pts[0])
    return pts


def _short_ref(ref):
    return str(ref).replace(REF_MANUAL + " ", "DM ").replace(REF_MANUAL, "DM")


def calc_table_layout(d, basin_id=None, placed=None):
    """Modern calculation sheet for one basin. Returns (prims, width, height) in text-height units."""
    p, r = d.p, d.r
    L = TableLayout()
    M, GAP, BODY = 1.5, 2.0, 0.9
    show_chk = bool(p.get("tbl_checks", True))
    show_ss = bool(p.get("tbl_storage", True))
    LW, RW = 46.0, 74.0
    W = M + LW + ((GAP + RW) if show_chk else 0.0) + M
    basin_id = basin_id or "SWM basin"
    placed = placed or datetime.datetime.now().strftime("%Y-%m-%d %H:%M")

    # ---- banner
    BH = 5.4
    L.rect(0, 0, W, BH, TBL["navy"], None, 1.2, 1)
    L.rect(0, BH * 0.5, W, BH, TBL["navy"], None, 0.0, 1)
    L.rect(0, BH, W, BH + 0.35, TBL["accent"], None, 0.0, 1)
    L.text(M, 1.95, "VDOT PERMANENT SWM BASIN \u2014 DESIGN CALCULATIONS", 1.5, TBL["white"], "L", True)
    L.text(M, 4.0, "%s  \u00B7  %s  \u00B7  %s" % (basin_id, p["basin_type"], REF_MANUAL), 0.85, TBL["sub"])
    cnt = [(s, sum(1 for c in d.checks if c[0] == s)) for s in (PASS, WARN, FAIL, INFO)]
    xr = W - M
    for (s, n) in reversed(cnt):
        lab = "%d %s" % (n, s)
        cw = len(lab) * TBL_CW * 0.85 + 1.8
        L.rect(xr - cw, 1.85, xr, 3.55, TBL_STATUS[s], None, 0.85, 2)
        L.text(xr - cw / 2.0, 2.7, lab, 0.85, TBL["white"], "C", True)
        xr -= cw + 0.6

    # ---- key-metric tiles
    fb = d.z_top - p["z_100"]
    tiles = [("TOP OF EMBANKMENT", "El. %.2f" % d.z_top),
             ("100-YR WSEL", "El. %.2f" % p["z_100"]),
             ("FREEBOARD", "%.2f ft" % fb),
             ("100-YR STORAGE", "%.2f ac-ft" % (r["V_100"] / 43560.0)),
             ("WQ DRAWDOWN", "%.1f hr" % r["drawdown_hr"]),
             ("CUT / FILL", "%.0f / %.0f CY" % (r["cut_cy"], r["fill_cy"]))]
    if not show_chk:
        tiles = [tiles[0], tiles[2], tiles[3]]
    TG, TH = 1.0, 4.4
    ty = BH + 0.35 + 1.3
    tw = (W - 2 * M - TG * (len(tiles) - 1)) / len(tiles)
    for i, (cap, val) in enumerate(tiles):
        x = M + i * (tw + TG)
        L.rect(x, ty, x + tw, ty + TH, TBL["tile"], TBL["rule"], 0.7, 1)
        L.rect(x, ty + 0.9, x + 0.3, ty + TH - 0.9, TBL["accent"] if cap == "FREEBOARD" else TBL["navy"], None, 0.0, 2)
        L.text(x + 1.1, ty + 1.3, cap, 0.72, TBL["text"], "L", True)
        L.text(x + 1.1, ty + 3.05, val, 1.4, TBL["text"], "L", True)
    y_sec = ty + TH + 1.6

    def section(x, y, w, title, cols, rows):
        L.rect(x, y, x + w, y + 2.0, TBL["band"], None, 0.0, 1)
        L.rect(x, y, x + 0.35, y + 2.0, TBL["navy"], None, 0.0, 2)
        L.text(x + 1.1, y + 1.0, title.upper(), 1.0, TBL["text"], "L", True)
        y += 2.0
        L.rect(x, y, x + w, y + 1.8, TBL["head"], None, 0.0, 1)
        cx = x
        for (hd, cw, al, st) in cols:
            tx = cx + 0.8 if al == "L" else (cx + cw - 0.8 if al == "R" else cx + cw / 2.0)
            L.text(tx, y + 0.9, hd.upper(), 0.72, TBL["text"], al, True)
            cx += cw
        y += 1.8
        L.line(x, y, x + w, y, TBL["edge"], 1)
        for ri, row in enumerate(rows):
            cells = []
            for (cell, (hd, cw, al, st)) in zip(row, cols):
                sz = 0.8 if st == "ref" else BODY
                cells.append([cell] if st == "pill" else tbl_wrap(cell, cw - 1.6, sz))
            n = max(len(c) for c in cells)
            rh = 1.8 + (n - 1) * 1.3
            if ri % 2 == 1:
                L.rect(x, y, x + w, y + rh, TBL["zebra"], None, 0.0, 1)
            cx = x
            for (lines, (hd, cw, al, st)) in zip(cells, cols):
                if st == "pill":
                    s = lines[0]
                    L.rect(cx + 0.7, y + rh / 2.0 - 0.62, cx + cw - 0.7, y + rh / 2.0 + 0.62, TBL_STATUS[s], None, 0.62, 2)
                    L.text(cx + cw / 2.0, y + rh / 2.0, s, 0.72, TBL["white"], "C", True)
                else:
                    col = TBL["text"]
                    sz = 0.8 if st == "ref" else BODY
                    tx = cx + 0.8 if al == "L" else (cx + cw - 0.8 if al == "R" else cx + cw / 2.0)
                    for li, t in enumerate(lines):
                        L.text(tx, y + 0.9 + li * 1.3, t, sz, col, al, st in ("bold", "key"))
                cx += cw
            y += rh
            L.line(x, y, x + w, y, TBL["rule"], 0)
        return y

    # ---- left column: summary + stage-storage
    x_l = M
    yl = section(x_l, y_sec, LW, "Design summary",
                 [("Parameter", 16.0, "L", "label"), ("Value", 30.0, "L", "key")], d.summary_rows())
    if show_ss:
        ss = r["stage_storage"]
        marks = {}
        for (nm, z) in (("WQ", p["z_wq"]), ("Design", p["z_des"]), ("Q100", p["z_100"]), ("Top", d.z_top)):
            if ss:
                j = min(range(len(ss)), key=lambda i: abs(ss[i][0] - z))
                if abs(ss[j][0] - z) < 0.26:
                    marks.setdefault(j, []).append(nm)
        rows = [("%.2f%s" % (z, ("  (%s)" % "/".join(marks[i])) if i in marks else ""), "%.0f" % a, "%.0f" % v, "%.3f" % (v / 43560.0))
                for i, (z, a, v) in enumerate(ss)]
        yl = section(x_l, yl + 1.6, LW, "Stage \u2013 storage",
                     [("Elevation (ft)", 14.5, "L", "value"), ("Area (sf)", 10.0, "R", "value"),
                      ("Storage (cf)", 11.0, "R", "value"), ("Storage (ac-ft)", 10.5, "R", "value")], rows)
    yr = yl
    # ---- right column: compliance checks
    if show_chk:
        order = {FAIL: 0, WARN: 1, PASS: 2, INFO: 3}
        rows = [(s, t, de, _short_ref(rf)) for (s, t, de, rf) in sorted(d.checks, key=lambda c: order[c[0]])]
        yr = section(M + LW + GAP, y_sec, RW, "VDOT compliance checks",
                     [("Status", 6.5, "C", "pill"), ("Criterion", 17.0, "L", "bold"),
                      ("Result", 36.5, "L", "value"), ("Reference", 14.0, "L", "ref")], rows)
    # ---- footer
    y = max(yl, yr) + 1.4
    L.line(M, y, W - M, y, TBL["rule"], 0)
    y += 1.3
    foot = ["Concept-level design aid. Final design requires reservoir routing, seepage / slope-stability analysis, "
            "structural design and approval by VDOT / DEQ.",
            "DM = %s.  Elevations in ft; volumes in cf unless noted." % REF_MANUAL,
            "Prepared by %s  \u00B7  Placed %s  \u00B7  Software created by %s  \u00B7  Build %s" % (current_login(), placed, APP_AUTHOR, BUILD_DATE)]
    for i, f in enumerate(foot):
        for t in tbl_wrap(f, W - 2 * M, 0.75):
            L.text(M, y, t, 0.75, TBL["text"], "L", i == 2)
            y += 1.15
    H = y + M - 0.5
    L.rect(0, 0, W, H, TBL["white"], TBL["edge"], 1.2, 0)
    return L.prims(), W, H


# ==========================================================================
#  MicroStation writer
# ==========================================================================
def part_plan_area(part):
    """Plan (XY-projected) area of a part in sq ft: a flat surface gives its own area; a closed
    solid gives its footprint (the larger of the up- and down-facing projected areas)."""
    up = dn = 0.0
    for f in part.faces:
        s = 0.0
        n = len(f)
        for i in range(n):
            x1, y1 = f[i][0], f[i][1]
            x2, y2 = f[(i + 1) % n][0], f[(i + 1) % n][1]
            s += x1 * y2 - x2 * y1
        if s > 0:
            up += s / 2.0
        else:
            dn -= s / 2.0
    return max(up, dn)


class MstnWriter(object):
    def __init__(self, unit_name):
        self.modelRef = ISessionMgr.GetActiveDgnModelRef()
        self.model = self.modelRef.GetDgnModel()
        self.dgnFile = ISessionMgr.GetActiveDgnFile()
        if not self.model.Is3d():
            raise RuntimeError("The active model is 2D. Open or create a 3D design model.")
        info = self.model.GetModelInfo()
        ft_m = 1200.0 / 3937.0 if unit_name.startswith("US") else 0.3048
        self.k = info.GetUorPerMeter() * ft_m
        try:
            self.go = info.GetGlobalOrigin()
        except Exception:
            self.go = DPoint3d(0.0, 0.0, 0.0)
        self._levels = {}
        self._colors = {}
        self._itypes = {}
        self._ilib = None           # keep the library alive: the ItemType object is owned by it
        self._ilibs = []
        self.water_data = None      # level -> values for the water-surface item types
        self.item_data = None       # dict of basin-wide values; None = do not attach item types
        self.item_errors = 0
        self.item_ok = 0
        self.last_item_error = ""

    def level_id(self, name):
        """HYD_SWM level id: file level, else copied from an attached level library (VDOT dgnlib),
        else created with the matrix ByLevel color / weight / solid style."""
        name = phys_level(name)
        if name in self._levels:
            return self._levels[name]
        lc = self.dgnFile.GetLevelCache()
        lh = lc.GetLevelByName(name)
        if not lh.IsValid():
            src = None
            try:
                src = lc.GetLevelByName(name, True)
            except Exception:
                src = None
            if src is not None and src.IsValid():
                try:
                    lh = lc.CopyLevel(src, True)
                    lc.Write()
                    lh = lc.GetLevelByName(name)
                except Exception:
                    lh = lc.GetLevelByName(name)
            if not lh.IsValid():
                lh = lc.CreateLevel(name, LEVEL_NULL_CODE, LEVEL_NULL_ID)
                spec = SWM_LEVELS.get(name)
                if spec is not None:
                    try:
                        elh = EditLevelHandle(lh)
                        col = spec[0] if isinstance(spec[0], int) else self.color(spec[0])
                        elh.SetByLevelColor(LevelDefinitionColor(col, self.dgnFile))
                        elh.SetByLevelWeight(spec[1])
                        try:
                            elh.SetDescription(spec[2])
                        except Exception:
                            pass
                    except Exception:
                        pass
                lc.Write()
                lh = lc.GetLevelByName(name)
        lid = lh.GetLevelId()
        self._levels[name] = lid
        return lid

    @staticmethod
    def by_level(setter):
        setter.SetColor(COLOR_BYLEVEL)
        setter.SetWeight(WEIGHT_BYLEVEL)
        try:
            setter.SetLinestyle(STYLE_BYLEVEL, None)
        except Exception:
            pass

    def item_type(self, tname=ITEM_TYPE, props=ITEM_PROPS):
        """Find or create the 'VDOT SWM Basin' item type library and the named item type."""
        if tname in self._itypes:
            return self._itypes[tname]
        lib = ItemTypeLibrary.FindByName(ITEM_LIB, self.dgnFile)
        if lib is None:
            lib = ItemTypeLibrary(ITEM_LIB, self.dgnFile, False)
        it = lib.GetItemTypeByName(tname)
        if it is None:
            it = lib.AddItemType(tname, False)
        changed = False
        for (nm, kind) in props:
            if it.GetPropertyByName(nm) is None:
                pr = it.AddProperty(nm, False)
                pr.SetType(CustomProperty.Type1.eDouble if kind == "d" else CustomProperty.Type1.eString)
                changed = True
        if changed:
            lib.Write()
            lib = ItemTypeLibrary.FindByName(ITEM_LIB, self.dgnFile)
            it = lib.GetItemTypeByName(tname) if lib is not None else None
            # earlier ItemType handles belong to the replaced library object
            self._itypes = {}
        if it is None:
            raise RuntimeError("item type library could not be created")
        # The ItemType is owned by the library; holding only the ItemType lets the library be
        # freed and the next ApplyCustomItem dereferences freed memory (MicroStation crash).
        self._ilib = lib
        self._ilibs.append(lib)
        self._itypes[tname] = it
        return it

    def attach_water_item(self, eeh, level):
        """Water-surface / trench item: only that element's own values."""
        tname, props = WATER_ITEM_TYPES[level]
        self.attach_typed(eeh, tname, props, (self.water_data or {}).get(level))

    def attach_typed(self, eeh, tname, props, vals):
        if self.item_data is None or vals is None or self.item_errors >= 25:
            return
        try:
            inst = CustomItemHost(eeh, False).ApplyCustomItem(self.item_type(tname, props))
            if inst is None:
                raise RuntimeError("ApplyCustomItem returned None")
            for (nm, kind) in props:
                if nm in vals:
                    inst.SetValue(nm, ECValue(float(vals[nm]) if kind == "d" else str(vals[nm])))
            inst.WriteChanges()
            self.item_ok += 1
        except Exception as ex:
            self._item_failed(tname, ex)

    def _item_failed(self, tname, ex):
        self.item_errors += 1
        if not self.last_item_error:
            self.last_item_error = "%s on '%s': %s" % (type(ex).__name__, tname, ex)

    def attach_item(self, eeh, component, level, elev=None, extra=None):
        """Attach the item type to an element that is already in the model."""
        if self.item_data is None or self.item_errors >= 25:
            return
        try:
            itype = self.item_type()
            host = CustomItemHost(eeh, False)
            inst = host.ApplyCustomItem(itype)
            if inst is None:
                raise RuntimeError("ApplyCustomItem returned None")
            vals = dict(self.item_data)
            vals.update({"Component": component, "Level": level,
                         "VDOTReference": LEVEL_REFS.get(level, "VDOT Drainage Manual Ch. 11")})
            if elev is not None:
                vals["Elevation"] = round(float(elev), 3)
            if extra:
                vals.update(extra)
            for (nm, kind) in ITEM_PROPS:
                if nm in vals:
                    inst.SetValue(nm, ECValue(float(vals[nm]) if kind == "d" else str(vals[nm])))
            inst.WriteChanges()
            self.item_ok += 1
        except Exception as ex:
            self._item_failed(component, ex)

    def set_levels_display(self, names, on):
        """Global level display on/off for the named levels (if they exist in the file)."""
        lc = self.dgnFile.GetLevelCache()
        n = 0
        for nm in names:
            lh = lc.GetLevelByName(nm)
            if lh.IsValid():
                elh = EditLevelHandle(lh)
                elh.SetDisplay(bool(on))
                n += 1
        if n:
            lc.Write()
        return n

    def color(self, rgb):
        if rgb not in self._colors:
            self._colors[rgb] = DgnColorMap.CreateElementColor(IntColorDef(rgb[0], rgb[1], rgb[2]), None, None, self.dgnFile)
        return self._colors[rgb]

    def write(self, parts, x0, y0, rot_deg, gg):
        c, s = math.cos(math.radians(rot_deg)), math.sin(math.radians(rot_deg))
        k, go = self.k, self.go
        ids = []

        def to_uor(q):
            X = x0 + q[0] * c - q[1] * s
            Y = y0 + q[0] * s + q[1] * c
            return DPoint3d(X * k + go.x, Y * k + go.y, q[2] * k + go.z)

        for part in parts:
            pf = PolyfaceHeader.CreateVariableSizeIndexed()
            for f in part.faces:
                pf.AddPolygon([to_uor(q) for q in f])
            try:
                pf.Compress()
            except Exception:
                pass
            eeh = EditElementHandle()
            st = MeshHeaderHandler.CreateMeshElement(eeh, None, pf, True, self.modelRef)
            if st != BentleyStatus.eSUCCESS:
                raise RuntimeError("Mesh creation failed for '%s'" % part.name)
            setter = ElementPropertiesSetter()
            setter.SetLevel(self.level_id(part.level))
            self.by_level(setter)
            if part.transparency > 0:
                setter.SetTransparency(part.transparency)
            setter.Apply(eeh)
            try:
                ElementPropertiesSetter.SetGraphicGroup(eeh, gg)
            except Exception:
                pass
            eeh.AddToModel()
            ids.append(eeh.GetElementId())
            if part.level in WATER_ITEM_TYPES:
                self.attach_water_item(eeh, part.level)
            elif phys_level(part.level) in LEVELS_OFF:
                a = part_plan_area(part)
                self.attach_item(eeh, part.name, phys_level(part.level), part.elev,
                                 {"Area_sf": round(a, 1), "Area_ac": round(a / 43560.0, 4)})
        return ids

    def write_contours(self, lines, labels, x0, y0, rot_deg, gg, text_h, level_key=None):
        """Contours as 3D line strings + elevation text (design-file feet in, UORs out).
        level_key: put every line on that component level (e.g. existing ground) instead of
        the proposed major / minor contour levels."""
        c, s = math.cos(math.radians(rot_deg)), math.sin(math.radians(rot_deg))
        k, go = self.k, self.go
        ids = []

        def to_uor(q):
            X = x0 + q[0] * c - q[1] * s
            Y = y0 + q[0] * s + q[1] * c
            return DPoint3d(X * k + go.x, Y * k + go.y, q[2] * k + go.z)

        def finish(eeh, level, comp, elev, tag=False):
            setter = ElementPropertiesSetter()
            setter.SetLevel(self.level_id(level))
            self.by_level(setter)
            setter.Apply(eeh)
            try:
                ElementPropertiesSetter.SetGraphicGroup(eeh, gg)
            except Exception:
                pass
            eeh.AddToModel()
            ids.append(eeh.GetElementId())
            if tag:
                self.attach_typed(eeh, CONTOUR_ITEM_TYPE, [("Elevation", "d")], {"Elevation": round(float(elev), 2)})

        is3d = self.model.Is3d()
        for (z, major, pts) in lines:
            lev = level_key or ("SWM-Contour-Major" if major else "SWM-Contour-Minor")
            kind = "existing" if level_key else ("major" if major else "minor")
            for i0 in range(0, len(pts) - 1, 4000):      # line strings hold max 5000 vertices
                chunk = pts[i0:i0 + 4001]
                if len(chunk) < 2:
                    continue
                arr = DPoint3dArray()
                for q in chunk:
                    arr.append(to_uor(q))
                eeh = EditElementHandle()
                if LineStringHandler.CreateLineStringElement(eeh, None, arr, is3d, self.modelRef) == BentleyStatus.eSUCCESS:
                    finish(eeh, lev, "Contour (%s)" % kind, z, tag=True)
        if labels:
            dm = self.model
            font = DgnFontManager.GetDefaultTrueTypeFont()
            th = text_h * k
            for (x, y, z, ang, txt, major) in labels:
                tbp = TextBlockProperties.Create(dm)
                pp = ParagraphProperties.Create(dm)
                pp.SetJustification(TextElementJustification.eCenterMiddle)
                rp = RunProperties.Create(font, DPoint2d(th, th), dm)
                tb = TextBlock(tbp, pp, rp, dm)
                tb.AppendText(txt)
                tb.SetUserOrigin(to_uor((x, y, z)))
                tb.SetOrientation(RotMatrix.FromAxisAndRotationAngle(2, math.radians(ang + rot_deg)))
                tb.PerformLayout()
                eeh = EditElementHandle()
                if TextHandlerBase.CreateElement(eeh, None, tb) == TextBlockToElementResult.eTEXTBLOCK_TO_ELEMENT_RESULT_Success:
                    finish(eeh, "SWM-Contour-Text", "Contour label", z)
        return ids

    def write_table(self, prims, X0, Y0, Z0, h, gg):
        """Draw a calc table (layout units x h ft) with its top-left corner at design-file feet X0,Y0,Z0."""
        k, go = self.k, self.go
        is3d = self.model.Is3d()
        lid = self.level_id(TBL_LEVEL)
        ids = []

        def P(u, v, dz=0.0):
            return DPoint3d((X0 + u * h) * k + go.x, (Y0 - v * h) * k + go.y, (Z0 + dz) * k + go.z)

        def finish(eeh, rgb, weight=0, comp="Calc table"):
            setter = ElementPropertiesSetter()
            setter.SetLevel(lid)
            setter.SetColor(self.color(rgb))
            setter.SetWeight(weight)
            setter.Apply(eeh)
            try:
                ElementPropertiesSetter.SetGraphicGroup(eeh, gg)
            except Exception:
                pass
            eeh.AddToModel()
            ids.append(eeh.GetElementId())

        lift = 0.002 * h
        font = DgnFontManager.GetDefaultTrueTypeFont()
        just = {"L": TextElementJustification.eLeftMiddle, "C": TextElementJustification.eCenterMiddle,
                "R": TextElementJustification.eRightMiddle}
        for pr in prims:
            if pr[0] == "rect":
                (x0, y0, x1, y1, fill, edge, rad) = pr[1:]
                arr = DPoint3dArray()
                for (u, v) in round_rect_pts(x0, y0, x1, y1, rad):
                    arr.append(P(u, v))
                eeh = EditElementHandle()
                if ShapeHandler.CreateShapeElement(eeh, None, arr, is3d, self.modelRef) != BentleyStatus.eSUCCESS:
                    continue
                if fill is not None:
                    try:
                        eeh.GetHandler().AddSolidFill(eeh, self.color(fill), True)
                    except Exception:
                        pass
                finish(eeh, edge if edge is not None else (fill or TBL["edge"]), 0,
                       "Calc table - cell fill" if fill is not None else "Calc table - frame")
            elif pr[0] == "line":
                (x0, y0, x1, y1, rgb, wt) = pr[1:]
                arr = DPoint3dArray()
                arr.append(P(x0, y0, lift))
                arr.append(P(x1, y1, lift))
                eeh = EditElementHandle()
                if LineStringHandler.CreateLineStringElement(eeh, None, arr, is3d, self.modelRef) == BentleyStatus.eSUCCESS:
                    finish(eeh, rgb, wt, "Calc table - grid line")
            else:
                (x, y, txt, size, rgb, jt, bold) = pr[1:]
                th = size * h * k
                tbp = TextBlockProperties.Create(self.model)
                pp = ParagraphProperties.Create(self.model)
                pp.SetJustification(just[jt])
                rp = RunProperties.Create(font, DPoint2d(th, th), self.model)
                rp.SetColor(self.color(rgb))
                if bold:
                    try:
                        rp.SetIsBold(True)
                    except Exception:
                        pass
                tb = TextBlock(tbp, pp, rp, self.model)
                tb.AppendText(txt)
                tb.SetUserOrigin(P(x, y, 2 * lift))
                tb.PerformLayout()
                eeh = EditElementHandle()
                if TextHandlerBase.CreateElement(eeh, None, tb) == TextBlockToElementResult.eTEXTBLOCK_TO_ELEMENT_RESULT_Success:
                    finish(eeh, rgb, 0, "Calc table - text")
        return ids

    @staticmethod
    def delete(ids, model_id=None):
        """Delete elements by id from the model they were placed in (default: the active model).
        Works whatever model is active (e.g. a 2D plan-sheet model)."""
        mref = ISessionMgr.GetActiveDgnModelRef()
        model = mref.GetDgnModel()
        if model_id is not None and model_id != model.GetModelId():
            try:
                lr = ISessionMgr.GetActiveDgnFile().LoadRootModelById(model_id, True)
                model = lr[1] if isinstance(lr, tuple) else lr
                mref = model
            except Exception:
                return 0
            if model is None:
                return 0
        n = 0
        for eid in ids:
            try:
                ref = model.FindElementByID(eid)
                if ref is None:
                    continue
                EditElementHandle(ref, mref).DeleteFromModel()
                n += 1
            except Exception:
                pass
        return n


# ==========================================================================
#  Contour / AOI shape reading from the design file (and its references)
# ==========================================================================
class MstnGround(object):
    """Reads an AOI shape and contour linework; returns design-file feet."""

    def __init__(self, unit_name):
        self.w = MstnWriter(unit_name)      # reuse the UOR / global-origin setup
        self.k, self.go = self.w.k, self.w.go
        self.root = self.w.modelRef
        self.errors = []                    # first few read failures (shown in the TIN tooltip)

    def note_error(self, where, ex):
        if len(self.errors) < 5:
            self.errors.append("%s: %s: %s" % (where, type(ex).__name__, ex))
    def to_ft(self, pt):
        return ((pt.x - self.go.x) / self.k, (pt.y - self.go.y) / self.k, (pt.z - self.go.z) / self.k)

    def transform_to_root(self, modelRef):
        tf = Transform()
        tf.InitIdentity()
        try:
            ref = modelRef
            guard = 0
            while ref is not None and ref.IsDgnAttachment() and guard < 20:
                att = ref.AsDgnAttachment()
                t = Transform()
                att.GetTransformToParent(t, True)
                tf = Transform.FromProduct(t, tf)
                ref = ref.GetParentModelRef()
                guard += 1
        except Exception:
            pass
        return tf

    def curve_points(self, eh, tf, spacing_ft):
        """Stroked vertex list (feet) for a linear element, or None."""
        try:
            cv = ICurvePathQuery.ElementToCurveVector(eh)
        except Exception:
            cv = None
        if cv is None:
            return None, False
        opts = IFacetOptions.CreateForCurves()
        try:
            opts.MaxEdgeLength = max(spacing_ft, 1.0) * self.k
        except Exception:
            pass
        pts = DPoint3dArray()
        cv.AddStrokePoints(pts, opts)
        if len(pts) < 2:
            return None, False
        tf.Multiply(pts)
        closed = False
        try:
            closed = bool(cv.IsClosedPath() or cv.IsAnyRegionType())
        except Exception:
            pass
        return [self.to_ft(p) for p in pts], closed

    def level_name(self, eh, modelRef):
        try:
            lid = ElementPropertiesGetter(eh).GetLevel()
            lh = modelRef.GetLevelCache().GetLevel(lid)
            return str(lh.GetName())
        except Exception:
            return ""

    # ---- AOI shape
    def shape_from_handle(self, eh):
        pts, closed = self.curve_points(eh, self.transform_to_root(eh.GetModelRef()), 5.0)
        if not pts or not closed or len(pts) < 3:
            return None
        poly = [(q[0], q[1]) for q in pts]
        if math.hypot(poly[0][0] - poly[-1][0], poly[0][1] - poly[-1][1]) < 1e-6:
            poly = poly[:-1]
        area, _ = poly_area_centroid(poly)
        return poly if abs(area) > 1.0 else None

    def shape_from_selection(self):
        try:
            ssm = SelectionSetManager.GetManager()
            for i in range(ssm.NumSelected()):
                eh = ElementHandle()
                ssm.GetElement(i, eh)
                poly = self.shape_from_handle(eh)
                if poly:
                    return poly
        except Exception:
            pass
        return None

    # ---- contours
    def _read_terrain(self, modelRef, depth, keep, box, raw, stats):
        """Terrain elements (Scalable Mesh / civil terrain, type 106) carry no linework of
        their own; collect their displayed contours (or facet vertices) via a graphics
        processor.  Some Scalable Meshes store Z in feet inside a metre-based mesh, which
        MicroStation then scales by 3.2808 - detect that against the element range."""
        model = modelRef.GetDgnModel()
        if model is None:
            return
        bx0, by0, bx1, by1 = box
        root_tf = self.transform_to_root(modelRef)
        for elRef in model.GetGraphicElements():
            try:
                eh = ElementHandle(elRef, modelRef)
                if eh.GetElementType() != 106:
                    continue
            except Exception:
                continue
            proc = _TerrainGraphics(self)
            try:
                ElementGraphicsOutput.Process(eh, proc, self.root)
            except Exception as ex:
                self.note_error("terrain model", ex)
                continue
            ranges = []
            try:
                r = DRange3d()
                eh.GetDisplayHandler().CalcElementRange(eh, r, None)
                if r.high.z > r.low.z:
                    lo = DPoint3dArray()
                    lo.append(r.low)
                    lo.append(r.high)
                    root_tf.Multiply(lo)
                    ranges.append((self.to_ft(lo[0])[2], self.to_ft(lo[1])[2]))
            except Exception:
                pass
            if ranges:
                stats.setdefault("terrain_z", []).extend(ranges)
            if proc.curves or proc.points:
                stats.setdefault("terrain_raw", []).append((proc.curves, proc.points))
        if depth < 6:
            try:
                atts = modelRef.GetDgnAttachments()
            except Exception:
                atts = None
            for att in (atts or []):
                try:
                    if att.IsDisplayed() and att.GetDgnModel() is not None:
                        self._read_terrain(att, depth + 1, keep, box, raw, stats)
                except Exception as ex:
                    self.note_error("terrain reference", ex)
        if depth:
            return
        groups = stats.pop("terrain_raw", [])
        zr = stats.pop("terrain_z", [])
        if not groups:
            return
        allz = sorted([q[2] for cs, ps in groups for c in cs for q in c[:1]] +
                      [p[2] for cs, ps in groups for p in ps[:2000]])
        scale = 1.0
        if allz and zr:
            zlo = min(a for a, b in zr)
            zhi = max(b for a, b in zr)
            zc = allz[len(allz) // 2]      # median: robust to the range-box edges some terrains draw
            if not (zlo - 1.0 <= zc <= zhi + 1.0) and zc and (zlo + zhi):
                ratio = zc / (0.5 * (zlo + zhi))
                for f in (SURVEY_FT_PER_M, 1.0 / SURVEY_FT_PER_M):
                    if abs(ratio / f - 1.0) < 0.02:
                        scale = 1.0 / f
                        break
        stats["terrain_zscale_detected"] = scale
        if not getattr(self, "terrain_unit_fix", False):
            scale = 1.0         # default: keep Z exactly as MicroStation displays it
        stats["terrain_zscale"] = scale
        box_z = [v for ab in zr for v in ab]
        n = 0
        for cs, ps in groups:
            for c in cs:
                if any(abs(c[0][2] - v) < 1e-3 for v in box_z):
                    continue            # element range-box edge, not a contour
                run = []
                for q in c:
                    if bx0 <= q[0] <= bx1 and by0 <= q[1] <= by1 and keep(q[0], q[1]):
                        run.append((q[0], q[1], q[2] * scale))
                    elif run:
                        raw.append(run)
                        run = []
                if run:
                    raw.append(run)
                    n += 1
            for p in ps:
                if bx0 <= p[0] <= bx1 and by0 <= p[1] <= by1 and keep(p[0], p[1]):
                    raw.append([(p[0], p[1], p[2] * scale)])
                    n += 1
        if n:
            stats["elements"] += n
            stats["levels"].add("Terrain model")

    def read_contours(self, aoi, level_filter, buffer_ft, spacing_ft, max_pts=8000, include_terrain=True):
        """Collect constant-elevation linework on matching levels, clipped to AOI + buffer.
        Terrain models (Scalable Mesh / civil terrain) contribute their displayed contours."""
        filt = (level_filter or "").strip().upper()
        xs = [q[0] for q in aoi]
        ys = [q[1] for q in aoi]
        bx0, bx1 = min(xs) - buffer_ft, max(xs) + buffer_ft
        by0, by1 = min(ys) - buffer_ft, max(ys) + buffer_ft
        stats = {"elements": 0, "models": 0, "levels": set()}
        raw = []

        def keep(x, y):
            if not (bx0 <= x <= bx1 and by0 <= y <= by1):
                return False
            return point_in_poly(x, y, aoi) or dist_to_poly_edges(x, y, aoi) <= buffer_ft

        def scan(modelRef, depth):
            model = modelRef.GetDgnModel()
            if model is None:
                return
            stats["models"] += 1
            tf = self.transform_to_root(modelRef)
            for elRef in model.GetGraphicElements():
                try:
                    eh = ElementHandle(elRef, modelRef)
                except Exception:
                    eh = ElementHandle(elRef)
                lname = self.level_name(eh, modelRef)
                if lname.upper().startswith(("SWM-", "HYD_SWM_")):
                    continue
                if filt and filt not in lname.upper():
                    continue
                pts, _ = self.curve_points(eh, tf, spacing_ft)
                if not pts:
                    continue
                zs = [q[2] for q in pts]
                if not filt and (max(zs) - min(zs)) > 0.01:
                    continue            # no filter: only constant-Z linework counts as a contour
                run = []
                for q in pts:
                    if keep(q[0], q[1]):
                        run.append(q)
                    elif run:
                        raw.append(run)
                        run = []
                if run:
                    raw.append(run)
                stats["elements"] += 1
                stats["levels"].add(lname)
            if depth < 6:
                try:
                    atts = modelRef.GetDgnAttachments()
                except Exception:
                    atts = None
                for att in (atts or []):
                    try:
                        if att.IsDisplayed() and att.GetDgnModel() is not None:
                            scan(att, depth + 1)
                    except Exception as ex:
                        self.note_error("reference", ex)

        scan(self.root, 0)
        if include_terrain:
            self._read_terrain(self.root, 0, keep, (bx0, by0, bx1, by1), raw, stats)
        sp = max(spacing_ft, 1.0)
        npts = sum(len(c) for c in raw)
        while True:
            cont = [resample_polyline(c, sp) if len(c) > 1 else c for c in raw]
            n = sum(len(c) for c in cont)
            if n <= max_pts or sp > 200:
                break
            sp *= 1.5
        stats["levels"] = sorted(stats["levels"])
        stats["spacing"] = sp
        stats["raw_pts"] = npts
        stats["errors"] = list(self.errors)
        return cont, stats


SURVEY_FT_PER_M = 3937.0 / 1200.0


class _TerrainGraphics(IElementGraphicsProcessor if HAVE_MSTN else object):
    """Collects a terrain element's displayed contours (constant-Z strings) and any
    facet vertices, in design-file feet."""

    def __init__(self, ground):
        IElementGraphicsProcessor.__init__(self)
        self.g = ground
        self.tf = None
        self.curves = []
        self.points = []

    def _ProcessAsFacets(self, isPolyface):
        return True

    def _ProcessAsBody(self, isCurved):
        return False

    def _AnnounceTransform(self, trans):
        self.tf = trans

    def _pts(self, arr):
        if self.tf is not None:
            self.tf.Multiply(arr)
        return [self.g.to_ft(p) for p in arr]

    def _ProcessCurveVector(self, curves, isFilled):
        try:
            arr = DPoint3dArray()
            curves.AddStrokePoints(arr, IFacetOptions.CreateForCurves())
            if len(arr) >= 2:
                pts = self._pts(arr)
                zs = [q[2] for q in pts]
                if max(zs) - min(zs) < 0.01:      # contour, not a triangle edge / boundary
                    self.curves.append(pts)
        except Exception:
            pass
        return BentleyStatus.eSUCCESS

    def _ProcessFacets(self, meshData, isFilled):
        try:
            arr = DPoint3dArray()
            for p in meshData.Point:
                arr.append(p)
            if len(self.points) < 200000:
                self.points.extend(self._pts(arr))
        except Exception:
            pass
        return BentleyStatus.eSUCCESS


class ShapePickTool(DgnElementSetTool if HAVE_MSTN else object):
    """Single-click locate tool for a closed shape; hands the element to a callback."""

    def __init__(self, toolId, on_pick):
        DgnElementSetTool.__init__(self, toolId)
        self.on_pick = on_pick
        self.m_self = self

    def _DoGroups(self):
        return False

    def _AllowSelection(self):
        return DgnElementSetTool.eUSES_SS_None

    def _NeedAcceptPoint(self):
        return False

    def _WantDynamics(self):
        return False

    def _OnPostLocate(self, path, cantAcceptReason):
        if not DgnElementSetTool._OnPostLocate(self, path, cantAcceptReason):
            return False
        try:
            eh = ElementHandle(path.GetHeadElem(), path.GetRoot())
            cv = ICurvePathQuery.ElementToCurveVector(eh)
            return cv is not None and (cv.IsClosedPath() or cv.IsAnyRegionType())
        except Exception:
            return False

    def _OnElementModify(self, eeh):
        try:
            self.on_pick(ElementHandle(eeh.GetElementRef(), eeh.GetModelRef()))
        except Exception as ex:
            self.on_pick(ex)
        return BentleyStatus.eERROR       # never modify the picked element

    def _OnRestartTool(self):
        self._ExitTool()

    def _OnResetButton(self, ev):
        self._ExitTool()
        return True


class PointPickTool(DgnPrimitiveTool if HAVE_MSTN else object):
    """Single data point (AccuSnap on); hands (x, y, z) in UORs - or None on reset - to a callback."""

    def __init__(self, on_pick, prompt):
        DgnPrimitiveTool.__init__(self, 0, 0)
        self.on_pick = on_pick
        self.prompt = prompt
        self.m_self = self

    def _OnPostInstall(self):
        try:
            AccuSnap.GetInstance().EnableSnap(True)
        except Exception:
            pass
        try:
            NotificationManager.OutputPrompt(self.prompt)
        except Exception:
            pass
        DgnPrimitiveTool._OnPostInstall(self)

    def _OnDataButton(self, ev):
        pt = ev.GetPoint()
        cb, self.on_pick = self.on_pick, None
        self._ExitTool()
        if cb:
            cb((float(pt.x), float(pt.y), float(pt.z)))
        return True

    def _OnResetButton(self, ev):
        cb, self.on_pick = self.on_pick, None
        self._ExitTool()
        if cb:
            cb(None)
        return True

    def _OnRestartTool(self):
        self._ExitTool()


# ==========================================================================
#  UI
# ==========================================================================
QSS = """
* { font-family: 'Segoe UI'; font-size: 10pt; color: #E6EDF3; }
QWidget#root { background: #0D1117; }
QLabel#title { font-size: 16pt; font-weight: 600; color: #F0F6FC; }
QLabel#subtitle { color: #8B949E; font-size: 9pt; }
QLabel#chip { border-radius: 10px; padding: 3px 10px; font-weight: 600; }
QFrame#card { background: #161B22; border: 1px solid #30363D; border-radius: 10px; }
QTabWidget::pane { border: 1px solid #30363D; border-radius: 8px; background: #161B22; top: -1px; }
QTabBar { font-family: 'Segoe UI'; font-size: 10pt; font-weight: 600; }
QTabBar::tab { background: transparent; color: #8B949E; font-family: 'Segoe UI'; font-size: 10pt; font-weight: 600; padding: 7px 14px; border: none; border-bottom: 2px solid transparent; }
QTabBar QToolButton { background: #161B22; border: 1px solid #30363D; border-radius: 4px; }
QTabBar::tab:selected { color: #F0F6FC; border-bottom: 2px solid #2F81F7; }
QTabBar::tab:hover { color: #E6EDF3; }
QGroupBox { border: 1px solid #30363D; border-radius: 8px; margin-top: 14px; padding: 8px 8px 4px 8px; background: #0D1117; }
QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; color: #F5A15C; font-weight: 600; }
QFrame#banner { background: #003865; border: none; border-bottom: 3px solid #E87722; border-radius: 10px; }
QFrame#banner QLabel { background: transparent; }
QFrame#banner QLabel#title { color: #FFFFFF; }
QFrame#banner QLabel#subtitle { color: #C4DAEE; }
QFrame#banner QPushButton#themeBtn { background: #0B4A80; border: 1px solid #2F6CA3; color: #FFFFFF; }
QFrame#banner QPushButton#themeBtn:hover { background: #E87722; border: 1px solid #E87722; }
QDoubleSpinBox, QSpinBox, QComboBox, QLineEdit { background: #0D1117; border: 1px solid #30363D; border-radius: 6px; padding: 3px 6px; min-height: 22px; }
QDoubleSpinBox:focus, QSpinBox:focus, QComboBox:focus, QLineEdit:focus { border: 1px solid #2F81F7; }
QDoubleSpinBox:disabled, QSpinBox:disabled, QComboBox:disabled, QLineEdit:disabled { color: #6E7681; background: #161B22; }
QComboBox QAbstractItemView { background: #161B22; selection-background-color: #1F6FEB; border: 1px solid #30363D; }
QCheckBox::indicator { width: 16px; height: 16px; border-radius: 4px; border: 1px solid #30363D; background: #0D1117; }
QCheckBox::indicator:checked { background: #2F81F7; border: 1px solid #2F81F7; }
QPushButton { background: #21262D; border: 1px solid #30363D; border-radius: 8px; padding: 8px 14px; font-weight: 600; }
QPushButton:hover { background: #30363D; }
QPushButton#primary { background: #238636; border: 1px solid #2EA043; color: white; }
QPushButton#primary:hover { background: #2EA043; }
QPushButton#primary:disabled { background: #1B3A24; color: #6E7681; }
QPushButton#danger { color: #F85149; }
QPushButton:disabled, QPushButton#danger:disabled { color: #6E7681; }
QScrollArea { border: none; background: transparent; }
QScrollArea > QWidget > QWidget#scrollInner { background: transparent; }
QScrollArea > QWidget { background: transparent; }
QScrollBar:vertical { background: transparent; width: 10px; }
QScrollBar::handle:vertical { background: #30363D; border-radius: 5px; min-height: 30px; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; }
QTextBrowser, QTableWidget { background: #0D1117; border: none; border-radius: 6px; gridline-color: #21262D; }
QHeaderView::section { background: #161B22; color: #8B949E; border: none; padding: 4px; }
QSplitter::handle { background: #0D1117; }
QDialog, QMessageBox, QInputDialog { background: #161B22; }
QMessageBox QLabel, QDialog QLabel { color: #E6EDF3; background: transparent; }
QMessageBox QPushButton { min-width: 72px; }
QToolTip { background: #161B22; color: #E6EDF3; border: 1px solid #30363D; padding: 4px; }
"""

STATUS_COLORS = {PASS: ("#3FB950", "#0F2A17"), WARN: ("#D29922", "#2E2208"), FAIL: ("#F85149", "#3A1214"), INFO: ("#58A6FF", "#0C2340")}

# Compliance card title (prefix) -> input widget it jumps to when clicked. Longest prefixes first.
CHECK_KEYS = (
    ("100-yr conveyance", "q100"), ("Anti-seep collars", "n_collars"), ("Anti-vortex", "anti_vortex"),
    ("Area of interest", "ground_src"), ("Existing ground source", "ground_src"), ("Ground coverage", "aoi_buffer"),
    ("Auxiliary spillway crest", "z_es_override"), ("Auxiliary spillway head", "z_es_override"),
    ("Auxiliary spillway width", "es_w_override"), ("Barrel invert", "inv_in"), ("Barrel outlet", "barrel_s"),
    ("Barrel pipe material", "pipe_mat"), ("Bottom slope", "s_bot"), ("Dry basin bottom slope", "s_bot"),
    ("Concrete cradle", "cradle"), ("Corner radius", "corner_r"), ("Cutoff", "trench"),
    ("Depth to primary outflow", "z_riser"), ("Riser crest", "z_riser"), ("Embankment / foundation soils", "soils_ok"),
    ("Embankment freeboard", "z_top_override"), ("Embankment height", "z_top_override"),
    ("Embankment seepage design", "seepage"), ("Seepage control", "seepage"), ("Embankment top width", "top_w"),
    ("Maintenance access", "top_w"), ("Length : width", "L"), ("Permanent pool depth", "z_pool"), ("Ponded depths", "z_100"),
    ("Principal spillway (no auxiliary)", "es"), ("Principal spillway capacity", "barrel_d_in"),
    ("Riser flotation", "base_proj"), ("Safety bench", "bench"), ("Safety fencing", "m_in"), ("Safety slope", "m_in"),
    ("Interior side slope", "m_in"), ("Exterior side slope", "m_ex"), ("Sediment forebay", "forebay"),
    ("Seepage & slope stability", "stability_ok"), ("Spillway fits", "es_offset"), ("Spillway in natural ground", "es_side"),
    ("Stage order", "z_wq"), ("Trash rack (Std", "trash_rack"), ("Trash rack access", "rack_mat"),
    ("Trash rack mounting", "rack_mat"), ("WQV drawdown", "wq_orifice_in"),
)


def check_key(title):
    for pre, key in CHECK_KEYS:
        if title.startswith(pre):
            return key
    return None


# Plain-language "how to fix" guidance for every check that can WARN or FAIL. Keyed by check title;
# (title, status) entries override the title entry for that status. Kept ASCII so the VBA port matches.
CHECK_ADVICE = {
    "Ground coverage":
        "Part of the grading falls outside the contour data, so the ground there is estimated. Increase the AOI buffer "
        "and pick the AOI shape again, draw a larger AOI shape, add contours or a terrain model that cover the area, "
        "or move / shrink the basin so it stays on surveyed ground.",
    "Area of interest":
        "The basin's grading limits (red toe of slope) and outlet run past the AOI shape you picked. Draw a larger "
        "closed shape that encloses the whole basin including its side slopes and outlet, then pick it again with "
        "'Centre in shape, align to long axis' ticked; or reduce the bottom length / width. If the shape only marks "
        "the site, this warning can be ignored - it does not change the design.",
    "Existing ground source":
        "Contours were selected but none were read. Click 'Pick AOI Shape & Read Contours' and pick a closed shape "
        "over the contour linework, check 'Contour level contains' matches your contour level names (default CONT), "
        "or set Ground source to the planar (typed) values.",
    "Stage order":
        "Elevations must rise in this order: floor (or permanent pool) < WQ WSEL <= design WSEL < 100-yr WSEL < top "
        "of embankment. Correct the elevation named in the result - usually raise the 100-yr WSEL or lower the bottom "
        "elevation - or set Top El. override to 0 (auto).",
    "Embankment freeboard":
        "Raise the top of embankment to at least the 100-yr WSEL + 1.0 ft (2.0 ft with no emergency spillway): set "
        "Top El. override to 0 (auto). Alternatively provide an emergency spillway or add storage to lower the 100-yr WSEL.",
    ("Interior side slope", WARN):
        "Slopes steeper than 3H:1V are accepted only with documented geotechnical / structural approval. Flatten the "
        "Interior slope to 3H:1V or flatter, or keep the approval on file.",
    ("Interior side slope", FAIL):
        "Flatten the Interior slope to 3H:1V or flatter. 2H:1V is the absolute limit and needs documented "
        "geotechnical / structural approval (tick the approval box).",
    ("Exterior side slope", WARN):
        "Slopes steeper than 3H:1V are accepted only with documented geotechnical / structural approval. Flatten the "
        "Exterior slope to 3H:1V or flatter, or keep the approval on file.",
    ("Exterior side slope", FAIL):
        "Flatten the Exterior slope to 3H:1V or flatter. 2H:1V is the absolute limit and needs documented "
        "geotechnical / structural approval (tick the approval box).",
    "Corner radius":
        "The requested Floor corner radius does not fit the basin floor. Reduce it to the value shown or increase "
        "the bottom length / width.",
    "Embankment top width":
        "Set the embankment Top width to 10 ft or more.",
    "Length : width ratio":
        "Make the flow path longer: increase the Bottom length (L), reduce the Bottom width at outlet, or lower the "
        "Inlet / outlet width ratio (wedge shape, wider at the outlet). At least 2:1 is required, 3:1 is desirable.",
    "Dry basin bottom slope":
        "Set the Bottom slope between 0.5% and 2%.",
    "Depth to primary outflow":
        "Lower the Riser crest El. to no more than 3 ft above the basin bottom (or permanent pool). If more depth is "
        "needed, provide a safety bench and show safety fencing on the plans.",
    "Ponded depths":
        "Ponding is deeper than desirable (about 2 ft for WQ, 4 ft for the design storm). Enlarge the basin footprint "
        "(length / width) or flatten the side slopes so the same volume is stored shallower, then update the WSELs "
        "from the routing.",
    "Safety bench":
        "The 100-yr ponding is deeper than 3 ft. Tick 'Provide safety bench (ledge)' and set the Bench elevation "
        "between the floor and the top of embankment, or flatten the interior slope to 4H:1V and show fencing.",
    "Embankment seepage design":
        "The embankment is over 15 ft high or holds a permanent pool. Design it with seepage controls (filter "
        "diaphragm, cutoff trench) or as a zoned embankment per DEQ, reviewed by a geotechnical engineer. For a dry "
        "basin, lowering the embankment to 15 ft or less clears this warning.",
    "Embankment / foundation soils":
        "Confirm in the geotechnical report that fill and foundation soils are ML or CL (AASHTO A-4 or finer), then "
        "tick the soils verified box. Otherwise undercut at least 4 ft and replace, or use a liner / membrane trench.",
    "Cutoff / core trench":
        "Tick 'Provide cutoff trench under the embankment centreline' and set the Trench depth to at least 4 ft.",
    "Seepage & slope stability analysis":
        "Have a seepage and slope-stability analysis done (FS of 1.5 or more for normal pool and rapid drawdown), "
        "then tick 'Seepage & slope stability analysis complete'.",
    "Auxiliary spillway crest":
        "Raise the emergency spillway crest to at least the design-storm WSEL + 1 ft: set Crest El. override to 0 (auto).",
    "Auxiliary spillway head":
        "The 100-yr WSEL must be above the emergency spillway crest. Set Crest El. override to 0 (auto) or check the "
        "100-yr WSEL.",
    "Auxiliary spillway width":
        "Widen the emergency spillway to the required width shown: set Bottom width override to 0 (auto) or enter a "
        "larger width. More head (higher top of embankment) also reduces the width needed.",
    "100-yr conveyance (no overtopping)":
        "The principal and emergency spillways together must pass the 100-yr flow without overtopping. Set the "
        "spillway Bottom width override to 0 (auto), enlarge the barrel Inside diameter, or raise the top of embankment.",
    ("Spillway in natural ground", WARN):
        "The spillway control section is on fill but has a non-erodible lining. Preferably move it into natural "
        "ground (change Location / Offset along side - 'Suggest fixes' finds spots in cut); otherwise detail the "
        "armoured lining on the plans.",
    ("Spillway in natural ground", FAIL):
        "The spillway is on fill with a vegetated lining. Move it into natural ground (change Location / Offset along "
        "side - 'Suggest fixes' finds spots in cut) or change the Lining to riprap / concrete.",
    "Spillway fits embankment side":
        "The spillway notch runs onto the rounded corners. Move the Offset along side closer to 0, narrow the "
        "spillway, put it on the longer side, or lengthen the basin.",
    "Principal spillway (no auxiliary)":
        "With no emergency spillway the riser and barrel must pass the 100-yr flow at 50% clogged. Tick 'Provide "
        "emergency spillway', or enlarge the barrel Inside diameter and riser.",
    "Riser crest":
        "Set the Riser crest El. between the WQ WSEL and the design-storm WSEL.",
    "Trash rack (Std. SWM-DR)":
        "Tick 'Trash rack (WQ orifice cage + riser top rack)' for the circular riser.",
    "Barrel pipe material":
        "Use reinforced concrete pipe (RCP) with rubber gasket joints for the barrel through the embankment.",
    "Concrete cradle":
        "Tick 'Full-length concrete cradle (Std. SWM-DR)' under the barrel.",
    "Anti-seep collars":
        "Set Number of collars to 0 (auto) or enter at least the required number shown.",
    "Barrel invert at riser":
        "Set the barrel Invert at riser at or below the basin outlet floor so the riser drains completely.",
    "Barrel outlet":
        "The barrel outlet is above existing ground. Lower the Invert at riser, steepen the barrel Slope, or move the "
        "outlet to lower ground.",
    "Riser flotation":
        "Riser buoyancy safety factor is under 1.25. Increase the Base slab projection or Base slab thickness, or "
        "anchor the riser per the structural design.",
    "WQV drawdown time":
        "The water-quality volume drains in under 30 hours. Reduce the WQ orifice diameter.",
    "Permanent pool depth":
        "Lower the Permanent pool El. to no more than 3 ft above the floor (or raise the floor), and provide a drain valve.",
    "Sediment forebay":
        "Tick 'Sediment forebay (stone berm at inlet end)'. If it is already on, raise the Forebay berm height until "
        "it holds the target volume shown.",
}


def check_advice(title, status):
    """How-to-fix guidance for a WARN / FAIL check, or '' for PASS / INFO and unknown titles."""
    if status not in (WARN, FAIL):
        return ""
    return CHECK_ADVICE.get((title, status)) or CHECK_ADVICE.get(title, "")


def stage_conflicts(vals, z_out, z_top):
    """Elevation inputs that break z_out <= pool (wet) < WQ <= design < Q100 < top. Returns {key: reason}."""
    wet = str(vals.get("basin_type", "")).startswith("Wet")
    seq = [("z_bot", z_out, "Floor")]
    if wet:
        seq.append(("z_pool", vals["z_pool"], "Permanent pool"))
    seq += [("z_wq", vals["z_wq"], "WQ WSEL"), ("z_des", vals["z_des"], "Design WSEL"), ("z_100", vals["z_100"], "100-yr WSEL"),
            ("z_top_override" if vals.get("z_top_override", 0) > 0 else None, z_top, "Top of embankment")]
    bad = {}
    for (ka, za, na), (kb, zb, nb) in zip(seq, seq[1:]):
        strict = not ((ka == "z_bot" and kb == "z_pool") or (ka == "z_wq" and kb == "z_des"))
        if (za >= zb) if strict else (za > zb):
            msg = "%s %.2f must be %s %s %.2f" % (na, za, "below" if strict else "at or below", nb, zb)
            for k in (ka, kb):
                if k:
                    bad.setdefault(k, msg)
    return bad


# ==========================================================================
#  Fix suggestions for FAIL / WARN compliance checks. Every candidate is verified with a trial
#  design: it is offered only if it clears the check (FAIL -> WARN/PASS, WARN -> PASS) without
#  adding a FAIL anywhere else.
# ==========================================================================
_RANK = {FAIL: 2, WARN: 1}


def _status_of(d, title):
    for c in d.checks:
        if c[1] == title:
            return c[0]
    return None


def _spillway_sites(d):
    """Spillway offsets (5 ft grid, both embankment sides) whose control section is in cut, nearest first."""
    p, r = d.p, d.r
    need = r["es_B"] + 2 * p["m_es"] * (d.z_top - d.z_sp) + 10.0
    max_off = max(0.0, (r["es_edge_len"] - need) / 2.0)
    n = int(max_off // 5.0)
    sides = [p["es_side"]] + [s for s in ("+Y side", "-Y side") if s != p["es_side"]]
    out = []
    for si, side in enumerate(sides):
        e = 2 if side.startswith("+") else 0
        a, b = d.crest_cl[d.ea(e)], d.crest_cl[d.eb(e)]
        d_e = v_unit((b[0] - a[0], b[1] - a[1], 0.0))
        mid = lerp3(a, b, 0.5)
        for k in range(-n, n + 1):
            off = 5.0 * k
            o = off * (-1.0 if e == 2 else 1.0)
            cut = d.zg(mid[0] + d_e[0] * o, mid[1] + d_e[1] * o) - d.z_sp
            if cut >= 0.25:
                out.append((si, abs(off - p["es_offset"]), side, off, cut))
    out.sort(key=lambda t: (t[0], t[1]))
    return [(side, off, cut) for _, _, side, off, cut in out]


def fix_candidates(d, title):
    """Candidate input changes for a check, as groups of (label, changes); the first candidate in each
    group that passes the trial is offered."""
    p, r = d.p, d.r
    low = p["z_pool"] if d.wet else d.z_out
    groups = []

    def one(label, **ch):
        groups.append([(label, ch)])

    def ladder(items):
        items = list(items)
        if items:
            groups.append(items)

    def bigger_barrels():
        ladder(("Enlarge the barrel to %d in. RCP" % dia, {"barrel_d_in": float(dia)})
               for dia in (24, 30, 36, 42, 48, 54, 60, 66, 72) if dia > p["barrel_d_in"] + 0.1)

    t = title
    if t == "Spillway in natural ground":
        ladder(("Move the spillway to the %s, offset %+.0f ft (control section %.1f ft in cut)" % (side, off, cut),
                {"es_side": side, "es_offset": off}) for side, off, cut in _spillway_sites(d)[:8])
        one("Armour the spillway on fill: %s lining" % ES_LININGS[1], es_lining=ES_LININGS[1])
    elif t == "Embankment freeboard":
        one("Use the automatic top of embankment (Q100 WSEL + %.1f ft)" % r["fb_req"], z_top_override=0.0)
    elif t in ("Interior side slope", "Exterior side slope"):
        k = "m_in" if t.startswith("Interior") else "m_ex"
        one("Flatten the slope to 3H:1V", **{k: 3.0})
        if 2.0 - 1e-6 <= p[k] < 3.0 and not p["geotech_ok"]:
            one("Keep %.1fH:1V with documented geotechnical approval" % p[k], geotech_ok=True)
    elif t == "Embankment top width":
        one("Widen the embankment top to 10 ft", top_w=10.0)
    elif t == "Length : width ratio":
        k = 1.5 * (1.0 + p["inlet_ratio"])                  # L / W at exactly 3:1
        one("Lengthen the basin to %.0f ft (3:1)" % math.ceil(k * p["W"]), L=float(math.ceil(k * p["W"])))
        one("Narrow the basin outlet end to %.0f ft (3:1)" % math.floor(p["L"] / k), W=float(math.floor(p["L"] / k)))
    elif t == "Dry basin bottom slope":
        s = 0.5 if p["s_bot"] < 0.5 else 2.0
        one("Set the bottom slope to %.1f%%" % s, s_bot=s)
    elif t == "Depth to primary outflow":
        z = round(low + 3.0, 2)
        if z >= p["z_wq"]:
            one("Lower the riser crest to El. %.2f (3 ft above the %s)" % (z, "pool" if d.wet else "floor"), z_riser=z)
    elif t == "Safety bench":
        zb = round((r["z_inlet_floor"] + d.z_top) / 2.0 * 2.0) / 2.0
        ladder([("Add a safety bench at El. %.2f" % p["z_bench"], {"bench": True}),
                ("Add a safety bench at El. %.2f" % zb, {"bench": True, "z_bench": zb})])
    elif t == "Embankment / foundation soils":
        one("Mark ML / CL embankment soils as confirmed (geotechnical report)", soils_ok=True)
    elif t == "Cutoff / core trench":
        one("Provide a %.0f ft deep cutoff trench" % max(4.0, p["trench_d"]), trench=True, trench_d=max(4.0, p["trench_d"]))
    elif t == "Seepage & slope stability analysis":
        one("Mark the seepage / slope-stability analysis (FS >= 1.5) as documented", stability_ok=True)
    elif t in ("Auxiliary spillway crest", "Auxiliary spillway head"):
        one("Use the automatic crest El. %.2f (design WSEL + 1 ft)" % round(p["z_des"] + 1.0, 2), z_es_override=0.0)
    elif t == "Auxiliary spillway width":
        if math.isfinite(r.get("es_L_req", float("inf"))):
            one("Use the required width (%.0f ft)" % max(p["es_min_w"], math.ceil(r["es_L_req"])), es_w_override=0.0)
    elif t == "100-yr conveyance (no overtopping)":
        one("Use the required auxiliary spillway width", es_w_override=0.0)
        if not p["es_full_q100"]:
            one("Size the auxiliary spillway for the full Q100", es_full_q100=True)
        bigger_barrels()
    elif t == "Spillway fits embankment side":
        other = "-Y side" if p["es_side"].startswith("+") else "+Y side"
        ladder([("Centre the spillway on the %s (offset 0)" % p["es_side"], {"es_offset": 0.0}),
                ("Move the spillway to the centre of the %s" % other, {"es_side": other, "es_offset": 0.0})])
    elif t == "Principal spillway (no auxiliary)":
        one("Provide an emergency (auxiliary) spillway", es=True)
        bigger_barrels()
    elif t == "Riser crest":
        z = round((p["z_wq"] + p["z_des"]) / 2.0, 2)
        one("Set the riser crest to El. %.2f (between WQ and design WSEL)" % z, z_riser=z)
    elif t == "Trash rack (Std. SWM-DR)":
        one("Add the Std. SWM-DR trash rack", trash_rack=True)
    elif t == "Barrel pipe material":
        one("Use RCP with rubber gasket joints", pipe_mat=DEFAULTS["pipe_mat"])
    elif t == "Concrete cradle":
        one("Add the full-length concrete cradle", cradle=True)
    elif t == "Anti-seep collars":
        one("Use the required number of collars (%d)" % r["n_collars_req"], n_collars=0)
    elif t == "Barrel invert at riser":
        one("Set the barrel invert to the outlet floor El. %.2f" % d.z_out, inv_in=round(d.z_out, 2))
    elif t == "Barrel outlet":
        ladder(("Steepen the barrel to %.1f%%" % s, {"barrel_s": s})
               for s in [0.5 * k for k in range(1, 11)] if s > p["barrel_s"] + 1e-6)
        ladder(("Lower the barrel invert to El. %.2f" % (p["inv_in"] - 0.5 * k), {"inv_in": round(p["inv_in"] - 0.5 * k, 2)})
               for k in range(1, 9))
    elif t == "Riser flotation":
        ladder(("Widen the riser base projection to %.1f ft" % (p["base_proj"] + 0.5 * k), {"base_proj": p["base_proj"] + 0.5 * k})
               for k in range(1, 9))
        ladder(("Thicken the riser base to %.1f ft" % (p["base_t"] + 0.5 * k), {"base_t": p["base_t"] + 0.5 * k})
               for k in range(1, 5))
    elif t == "WQV drawdown time":
        ladder(("Reduce the WQ orifice to %.2f in." % o, {"wq_orifice_in": o})
               for o in [p["wq_orifice_in"] - 0.25 * k for k in range(1, 20)] if o >= 0.5 - 1e-6)
    elif t == "Permanent pool depth":
        one("Set the permanent pool to El. %.2f (3 ft deep)" % (d.z_out + 3.0), z_pool=round(d.z_out + 3.0, 2))
    elif t == "Sediment forebay":
        if not p["forebay"]:
            one("Add a sediment forebay", forebay=True)
        else:
            ladder(("Raise the forebay berm to %.1f ft" % (p["fb_berm_h"] + 0.5 * k), {"fb_berm_h": p["fb_berm_h"] + 0.5 * k})
                   for k in range(1, 6))
    elif t == "Corner radius":
        one("Use the largest radius that fits (%.1f ft)" % (math.floor(r["corner_r"] * 10) / 10.0),
            corner_r=math.floor(r["corner_r"] * 10) / 10.0)
    elif t == "Existing ground source":
        one("Use the planar (typed) ground values", ground_src=GROUND_SOURCES[0])
    return groups


def suggest_fixes(vals, ground, title, limit=4):
    """Verified fixes for one check: [(label, changes, resulting status)], full fixes first."""
    try:
        base = BasinDesign(vals, ground, light=True)
    except Exception:
        return []
    st0 = _status_of(base, title)
    if st0 not in _RANK:
        return []
    nf0 = sum(1 for c in base.checks if c[0] == FAIL)
    out = []
    for grp in fix_candidates(base, title):
        for label, ch in grp:
            try:
                d2 = BasinDesign(dict(vals, **ch), ground, light=True)
            except Exception:
                continue
            st = _status_of(d2, title)
            nf = sum(1 for c in d2.checks if c[0] == FAIL)
            if _RANK.get(st, 0) < _RANK[st0] and nf <= nf0 - (1 if st0 == FAIL else 0):
                out.append((label, ch, st if st in (WARN, PASS) else PASS))
                break
        if len(out) >= limit:
            break
    out.sort(key=lambda f: _RANK.get(f[2], 0))
    return out


def auto_fix(vals, ground, max_steps=15):
    """Apply the best verified fix to each FAIL in turn. Returns (new inputs, applied labels, FAILs left)."""
    vals = dict(vals)
    done, tried = [], set()
    for _ in range(max_steps):
        try:
            d = BasinDesign(vals, ground, light=True)
        except Exception:
            break
        fails = [c[1] for c in d.checks if c[0] == FAIL and c[1] not in tried]
        if not fails:
            break
        tried.add(fails[0])
        fx = suggest_fixes(vals, ground, fails[0], limit=1)
        if fx:
            vals.update(fx[0][1])
            done.append(fx[0][0])
    try:
        left = [c[1] for c in BasinDesign(vals, ground, light=True).checks if c[0] == FAIL]
    except Exception:
        left = []
    return vals, done, left
def logo_pixmap(w, h=None, dpr=1.0):
    """Render the title logo (VDOT_logo.svg/.png beside the script if present, else LOGO_SVG)
    centred in a w x h pixmap, aspect ratio preserved. Returns None on failure."""
    h = h or w
    try:
        import os
        from PyQt5.QtSvg import QSvgRenderer
        from PyQt5.QtCore import QByteArray
        try:
            here = os.path.dirname(os.path.abspath(__file__))
        except Exception:
            here = os.getcwd()
        src = None
        for nm in LOGO_FILES:
            fp = os.path.join(here, nm)
            if os.path.isfile(fp):
                src = fp
                break
        W, H = int(round(w * dpr)), int(round(h * dpr))
        pm = QPixmap(W, H)
        pm.fill(Qt.transparent)
        qp = QPainter(pm)
        qp.setRenderHint(QPainter.Antialiasing)
        qp.setRenderHint(QPainter.SmoothPixmapTransform)
        if src and src.lower().endswith(".png"):
            img = QPixmap(src)
            sw, sh = float(img.width() or 1), float(img.height() or 1)
            draw = lambda rc: qp.drawPixmap(rc, img, QRectF(0, 0, sw, sh))
        else:
            r = QSvgRenderer(src) if src else QSvgRenderer(QByteArray(LOGO_SVG.encode("utf-8")))
            vb = r.viewBoxF()
            sw, sh = (vb.width() or 1.0), (vb.height() or 1.0)
            draw = lambda rc: r.render(qp, rc)
        k = min(W / sw, H / sh)
        dw, dh = sw * k, sh * k
        draw(QRectF((W - dw) / 2.0, (H - dh) / 2.0, dw, dh))
        qp.end()
        pm.setDevicePixelRatio(dpr)
        return pm
    except Exception:
        return None


# ---------------------------------------------------------------- light / dark theme
# Colours above are base keys; DARK_MAP / LIGHT_MAP translate each to the VDOT navy/orange palette
# used by the placed calc table (TBL). Keys missing from a map are used as-is.
THEME = {"mode": "dark"}
DARK_MAP = {
    "#0D1117": "#0A1626", "#161B22": "#0F2237", "#21262D": "#17304D", "#30363D": "#294A6F",
    "#E6EDF3": "#E7EEF6", "#F0F6FC": "#FFFFFF", "#C9D1D9": "#C4DAEE", "#8B949E": "#9AAEC4",
    "#6E7681": "#6C8399", "#2F81F7": "#E87722", "#1F6FEB": "#1D4F82", "#238636": "#E87722",
    "#2EA043": "#F28C3C", "#1B3A24": "#4B321D",
}
LIGHT_MAP = {
    "#E6EDF3": "#1F2328", "#F0F6FC": "#003865", "#C9D1D9": "#424A53", "#8B949E": "#57606A",
    "#6E7681": "#7D8792", "#0D1117": "#FFFFFF", "#161B22": "#F4F7FB", "#21262D": "#E5EDF6",
    "#30363D": "#C9D4E0", "#2F81F7": "#E87722", "#58A6FF": "#0969DA", "#1F6FEB": "#C4DAEE",
    "#238636": "#E87722", "#2EA043": "#D0661A", "#1B3A24": "#F3CDAE", "#F85149": "#CF222E",
    "#3FB950": "#1A7F37", "#D29922": "#B57600", "#39C5CF": "#1B7C83", "#7EE787": "#2DA44E",
    "#C9A86A": "#9A6B2E", "#B1BAC4": "#6E7781", "#0F2A17": "#DAFBE1", "#2E2208": "#FFF8C5",
    "#3A1214": "#FFEBE9", "#0C2340": "#DDF4FF", "#F5A15C": "#003865",
}
SETTINGS_ORG, SETTINGS_APP = "VDOT", "SWM Basin Generator"


def is_dark():
    return THEME["mode"] == "dark"


DIM_COLOR = "#58A6FF"      # plan dimension colour (dark theme; light theme maps via LIGHT_MAP)
DIM_TIER = 26              # pixel spacing between stacked dimension lines
DIM_FONT_PX = 15           # dimension text height in pixels
ZOOM_MIN, ZOOM_MAX = 0.25, 20.0


def tc(hexcol):
    """Theme colour: dark-theme hex in, current-theme hex out."""
    return (DARK_MAP if is_dark() else LIGHT_MAP).get(hexcol.upper(), hexcol)


def theme_qss():
    q = re.sub(r"#[0-9A-Fa-f]{6}", lambda m: tc(m.group(0)), QSS)
    if not is_dark():
        q += "QComboBox QAbstractItemView { selection-color: #1F2328; }\n"
    return q


def load_theme():
    try:
        v = QSettings(SETTINGS_ORG, SETTINGS_APP).value("theme", "dark")
        THEME["mode"] = "light" if str(v) == "light" else "dark"
    except Exception:
        pass


def save_theme():
    try:
        QSettings(SETTINGS_ORG, SETTINGS_APP).setValue("theme", THEME["mode"])
    except Exception:
        pass


PLAN_DIM_PADS = (34 + 3 * DIM_TIER, 44 + 3 * DIM_TIER, 28, 56)     # left, top, right, bottom margins of the dimensioned plan


def upright_rot(rot, page_rot):
    """Text angle (deg, clockwise) kept readable from the bottom or right once the whole drawing is turned by page_rot."""
    if not page_rot:
        return rot
    e = (rot + page_rot) % 360.0
    if e > 180.0:
        e -= 360.0
    return rot + 180.0 if (e > 89.5 or e < -90.5) else rot


class PreviewWidget(QWidget):
    """Plan or section preview drawn with QPainter."""

    def __init__(self, mode, parent=None):
        super(PreviewWidget, self).__init__(parent)
        self.mode = mode
        self.design = None
        self.setMinimumHeight(260)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.zoomable = True            # wheel zoom / drag pan / Fit on plan, section and dimension previews
        self.zoom = 1.0
        self.pan = QPointF(0.0, 0.0)
        self._drag = None
        self._zbtns = []
        self.page_rot = 0.0             # extra painter rotation (deg, clockwise) applied around the drawing - report north-up plan
        if self.zoomable:
            self.setCursor(Qt.OpenHandCursor)
            for txt, tip, fn in (("+", "Zoom in", lambda: self.zoom_by(1.25)),
                                 ("\u2212", "Zoom out", lambda: self.zoom_by(0.8)),
                                 ("Fit", "Zoom to fit (or double-click)", self.zoom_fit)):
                b = QPushButton(txt, self)
                b.setToolTip(tip)
                b.setFixedSize(44 if txt == "Fit" else 32, 28)
                b.setStyleSheet("QPushButton { padding: 0px; min-width: 0px; min-height: 0px; font-size: 15px; font-weight: 600; }")
                b.setCursor(Qt.PointingHandCursor)
                b.setFocusPolicy(Qt.NoFocus)
                b.clicked.connect(fn)
                self._zbtns.append(b)

    def set_design(self, d):
        self.design = d
        self.update()

    # ---- zoom / pan (Dimensions tab)
    def resizeEvent(self, ev):
        x = self.width() - 10
        for b in reversed(self._zbtns):
            x -= b.width()
            b.move(x, 8)
            x -= 4
        super(PreviewWidget, self).resizeEvent(ev)

    def zoom_by(self, k, at=None):
        if at is None:
            at = QPointF(self.width() / 2.0, self.height() / 2.0)
        nz = max(ZOOM_MIN, min(ZOOM_MAX, self.zoom * k))
        k = nz / self.zoom
        self.pan = QPointF(at.x() - (at.x() - self.pan.x()) * k, at.y() - (at.y() - self.pan.y()) * k)
        self.zoom = nz
        self.update()

    def zoom_fit(self):
        self.zoom, self.pan = 1.0, QPointF(0.0, 0.0)
        self.update()

    def wheelEvent(self, ev):
        if not self.zoomable:
            return super(PreviewWidget, self).wheelEvent(ev)
        steps = ev.angleDelta().y() / 120.0
        if steps:
            self.zoom_by(1.2 ** steps, QPointF(ev.pos()))
        ev.accept()

    def mousePressEvent(self, ev):
        if self.zoomable and ev.button() in (Qt.LeftButton, Qt.MiddleButton):
            self._drag = (QPointF(ev.pos()), QPointF(self.pan))
            self.setCursor(Qt.ClosedHandCursor)
            ev.accept()
            return
        super(PreviewWidget, self).mousePressEvent(ev)

    def mouseMoveEvent(self, ev):
        if self._drag is not None:
            p0, pan0 = self._drag
            self.pan = QPointF(pan0.x() + ev.pos().x() - p0.x(), pan0.y() + ev.pos().y() - p0.y())
            self.update()
            return
        super(PreviewWidget, self).mouseMoveEvent(ev)

    def mouseReleaseEvent(self, ev):
        if self._drag is not None:
            self._drag = None
            self.setCursor(Qt.OpenHandCursor)
            return
        super(PreviewWidget, self).mouseReleaseEvent(ev)

    def mouseDoubleClickEvent(self, ev):
        if self.zoomable:
            self.zoom_fit()
            return
        super(PreviewWidget, self).mouseDoubleClickEvent(ev)

    def paintEvent(self, ev):
        qp = QPainter(self)
        self.paint_to(qp)
        qp.end()

    def paint_to(self, qp):
        qp.setRenderHint(QPainter.Antialiasing)
        qp.fillRect(QRectF(0, 0, self.width(), self.height()), QColor(tc("#0D1117")))
        d = self.design
        if d is None:
            return
        try:
            if self.mode == "plan":
                self._plan(qp, d)
            elif self.mode == "dims":
                self._plan(qp, d, dims=True)
            else:
                self._section(qp, d)
        except Exception as ex:   # keep the UI alive on bad inputs
            qp.setPen(QColor(tc("#F85149")))
            qp.drawText(QRectF(0, 0, self.width(), self.height()), Qt.AlignCenter, "Preview error: %s" % ex)

    def _fit(self, xs, ys, pad=28, equal=True):
        """pad = one margin in pixels, or (left, top, right, bottom)."""
        pl, pt, pr, pb = (pad, pad, pad, pad) if isinstance(pad, (int, float)) else pad
        xmin, xmax, ymin, ymax = min(xs), max(xs), min(ys), max(ys)
        w, h = max(self.width() - pl - pr, 20), max(self.height() - pt - pb, 20)
        sx = w / max(xmax - xmin, 1e-6)
        sy = h / max(ymax - ymin, 1e-6)
        if equal:
            sx = sy = min(sx, sy)
        ox = pl + (w - (xmax - xmin) * sx) / 2.0
        oy = pb + (h - (ymax - ymin) * sy) / 2.0
        H = self.height()
        if self.zoomable:
            z, tx, ty = self.zoom, self.pan.x(), self.pan.y()
            return lambda x, y: QPointF((ox + (x - xmin) * sx) * z + tx, (H - (oy + (y - ymin) * sy)) * z + ty)
        return lambda x, y: QPointF(ox + (x - xmin) * sx, H - (oy + (y - ymin) * sy))

    def _poly(self, qp, f, pts, pen, brush=None):
        qp.setPen(pen)
        qp.setBrush(brush if brush is not None else Qt.NoBrush)
        qp.drawPolygon(QPolygonF([f(q[0], q[1]) for q in pts]))

    @staticmethod
    def plan_extent(d):
        """Local-axis points the plan view is fitted to, plus the AOI in local axes (or None)."""
        allp = d.toe + d.crest_out
        xs_fit = [q[0] for q in allp] + [d.x_end + 30]
        ys_fit = [q[1] for q in allp]
        aoi_l = None
        if d.tin is not None and d.tin.aoi:
            aoi_l = [d.to_local(q[0], q[1]) for q in d.tin.aoi]
            xs_fit += [q[0] for q in aoi_l]
            ys_fit += [q[1] for q in aoi_l]
        return xs_fit, ys_fit, aoi_l

    def _plan(self, qp, d, dims=False):
        p = d.p
        xs_fit, ys_fit, aoi_l = self.plan_extent(d)
        dims = bool(dims)
        f = self._fit(xs_fit, ys_fit, PLAN_DIM_PADS if dims else 28)
        if d.tin is not None:
            xa, xb, ya, yb = min(xs_fit) - 20, max(xs_fit) + 20, min(ys_fit) - 20, max(ys_fit) + 20
            zs = sorted(set(round(c[0][2], 2) for c in d.tin.contours if c))
            zmaj = set(z for z in zs if abs(z / 5.0 - round(z / 5.0)) < 1e-6)
            for c in d.tin.contours:
                loc = [d.to_local(q[0], q[1]) for q in c]
                if all(not (xa <= q[0] <= xb and ya <= q[1] <= yb) for q in loc):
                    continue
                major = round(c[0][2], 2) in zmaj
                qp.setPen(QPen(QColor(150, 120, 90, 200 if major else 110) if is_dark()
                               else QColor(120, 120, 120, 200 if major else 120), 1.3 if major else 0.8))
                qp.drawPolyline(QPolygonF([f(q[0], q[1]) for q in loc]))
            if aoi_l:
                self._poly(qp, f, aoi_l, QPen(QColor(tc("#39C5CF")), 1.5, Qt.DashLine))
        self._poly(qp, f, d.toe, QPen(QColor(255, 0, 0), 1.5, Qt.DashLine), QBrush(QColor(104, 150, 72, 60)))
        self._poly(qp, f, d.crest_out, QPen(QColor(tc("#7EE787")), 1.5), QBrush(QColor(104, 150, 72, 110)))
        self._poly(qp, f, d.R_top_in, QPen(QColor(tc("#7EE787")), 1.5), QBrush(QColor(176, 150, 104, 120)))
        if d.has_bench:
            self._poly(qp, f, d.bench_out, QPen(QColor(tc("#C9A86A")), 1), QBrush(QColor(176, 150, 104, 150)))
        if d.wet and p["water"]:
            wp = d.water_poly(p["z_pool"])
            if len(wp) >= 3:
                self._poly(qp, f, wp, QPen(Qt.NoPen), QBrush(QColor(38, 98, 160, 140)))
        self._poly(qp, f, d.R0, QPen(QColor(tc("#C9A86A")), 1.2))
        if p["contours"]:
            try:
                ct_lines, ct_labels = d.contour_annotation()
            except Exception:
                ct_lines, ct_labels = [], []
            for (z, major, pl) in ct_lines:
                if is_dark():
                    qp.setPen(QPen(QColor(240, 200, 150, 235) if major else QColor(225, 190, 150, 150), 1.4 if major else 0.8))
                else:
                    qp.setPen(QPen(QColor(122, 74, 24, 235) if major else QColor(150, 100, 50, 170), 1.4 if major else 0.8))
                qp.drawPolyline(QPolygonF([f(q[0], q[1]) for q in pl]))
            o = f(0.0, 0.0)
            px_ft = math.hypot(f(1.0, 0.0).x() - o.x(), f(1.0, 0.0).y() - o.y())
            fs = max(6.0, min(11.0, p["ct_text_h"] * px_ft))
            fnt = QFont("Segoe UI", 8)
            fnt.setPixelSize(int(round(fs)))
            qp.setFont(fnt)
            for (x, y, z, ang, txt, major) in ct_labels:
                c = f(x, y)
                qp.save()
                qp.translate(c)
                qp.rotate(upright_rot(-ang, self.page_rot))
                if is_dark():
                    qp.setPen(QColor(255, 220, 170) if major else QColor(235, 205, 170))
                else:
                    qp.setPen(QColor(110, 60, 15) if major else QColor(140, 90, 40))
                qp.drawText(QRectF(-40, -fs, 80, 2 * fs), Qt.AlignCenter, txt)
                qp.restore()
        if p["forebay"]:
            xf = d.r["fb_x"]
            qp.setPen(QPen(QColor(tc("#B1BAC4")), 3))
            qp.drawLine(f(xf, -p["W"] * 0.5), f(xf, p["W"] * 0.5))
        if d.es_geom:
            c, de, ne, B, m = d.es_geom
            pts = []
            for (sl, sn) in ((-1, -1), (1, -1), (1, 1), (-1, 1)):
                pts.append((c[0] + de[0] * sl * B / 2 + ne[0] * sn * (p["top_w"] / 2 + 12),
                            c[1] + de[1] * sl * B / 2 + ne[1] * sn * (p["top_w"] / 2 + 12)))
            self._poly(qp, f, pts, QPen(QColor(tc("#D29922")), 1.5), QBrush(QColor(210, 153, 34, 90)))
        lo, wo = d.r["riser_outer"]
        if d.circ:
            rpts = [(d.riser_x + lo / 2 * math.cos(2 * math.pi * k / 36), lo / 2 * math.sin(2 * math.pi * k / 36)) for k in range(36)]
        else:
            rpts = [(d.riser_x - lo / 2, -wo / 2), (d.riser_x + lo / 2, -wo / 2), (d.riser_x + lo / 2, wo / 2), (d.riser_x - lo / 2, wo / 2)]
        self._poly(qp, f, rpts, QPen(QColor(tc("#F0F6FC")), 1), QBrush(QColor(tc("#B1BAC4"))))
        qp.setPen(QPen(QColor(tc("#E6EDF3")), max(2.0, d.OD * 2)))
        qp.drawLine(f(d.x_start, 0), f(d.x_end, 0))
        if dims:
            self._plan_dims(qp, f, d)
        qp.setPen(QColor(tc("#8B949E")))
        qp.setFont(QFont("Segoe UI", 8))
        if dims:
            if getattr(self, "export", False):
                return
            hdr = QColor(tc("#0D1117"))
            hdr.setAlpha(220)
            qp.fillRect(QRectF(0, 0, self.width(), 42), hdr)
            qp.setPen(QColor(tc("#8B949E")))
            qp.drawText(10, 16, "PLAN DIMENSIONS (ft)  | zoom %d%%" % round(self.zoom * 100))
            qp.drawText(10, 32, "Mouse wheel = zoom at cursor  \u2022  drag = pan  \u2022  double-click / Fit = reset")
            return
        qp.drawText(10, 16, "PLAN (local axes) - flow ->  | riser, barrel, aux. spillway (amber)"
                    + ("  | proposed contours (tan)" if p["contours"] else "")
                    + ("  | existing contours (brown), AOI (cyan)" if d.tin is not None else ""))
        self._zoom_note(qp)

    def _zoom_note(self, qp):
        if getattr(self, "export", False):
            return
        qp.setPen(QColor(tc("#6E7681")))
        qp.setFont(QFont("Segoe UI", 8))
        qp.drawText(10, 32, ("zoom %d%%  \u2022  " % round(self.zoom * 100) if abs(self.zoom - 1.0) > 1e-6 else "")
                    + "wheel = zoom  \u2022  drag = pan  \u2022  double-click / Fit = reset")

    # ---- plan dimensions (screen-space drafting)
    @staticmethod
    def _bbox(pts):
        xs = [q[0] for q in pts]
        ys = [q[1] for q in pts]
        return min(xs), min(ys), max(xs), max(ys)

    def _dim_label(self, qp, c, txt, rot=0.0):
        fm = qp.fontMetrics()
        w, h = fm.horizontalAdvance(txt) + 8, fm.height() + 2
        qp.save()
        qp.translate(c)
        qp.rotate(upright_rot(rot, self.page_rot))
        bg = QColor(tc("#0D1117"))
        bg.setAlpha(225)
        qp.setPen(Qt.NoPen)
        qp.setBrush(bg)
        qp.drawRoundedRect(QRectF(-w / 2.0, -h / 2.0, w, h), 3, 3)
        qp.setPen(QColor(tc(DIM_COLOR)))
        qp.drawText(QRectF(-w / 2.0, -h / 2.0, w, h), Qt.AlignCenter, txt)
        qp.restore()

    def _arrow(self, qp, tip, ux, uy, size=8.0):
        """Filled arrowhead at tip pointing along (ux, uy)."""
        px, py = -uy, ux
        a = QPointF(tip.x() - ux * size + px * size * 0.38, tip.y() - uy * size + py * size * 0.38)
        b = QPointF(tip.x() - ux * size - px * size * 0.38, tip.y() - uy * size - py * size * 0.38)
        qp.setPen(Qt.NoPen)
        qp.setBrush(QColor(tc(DIM_COLOR)))
        qp.drawPolygon(QPolygonF([tip, a, b]))

    def _dim_linear(self, qp, p1, p2, feat1, feat2, txt, vertical):
        """Dimension between screen points p1-p2 (on the dimension line); extension lines from feat1/feat2."""
        col = QColor(tc(DIM_COLOR))
        ext = QPen(col, 0.8)
        qp.setPen(ext)
        for (pt, ft) in ((p1, feat1), (p2, feat2)):
            if vertical:
                s = 1.0 if pt.x() < ft.x() else -1.0
                qp.drawLine(QPointF(ft.x() - 3 * s, ft.y()), QPointF(pt.x() - 3 * s, pt.y()))
            else:
                s = 1.0 if pt.y() < ft.y() else -1.0
                qp.drawLine(QPointF(ft.x(), ft.y() - 3 * s), QPointF(pt.x(), pt.y() - 3 * s))
        qp.setPen(QPen(col, 1.1))
        qp.drawLine(p1, p2)
        L = math.hypot(p2.x() - p1.x(), p2.y() - p1.y())
        if L < 1e-6:
            return
        ux, uy = (p2.x() - p1.x()) / L, (p2.y() - p1.y()) / L
        self._arrow(qp, p1, -ux, -uy)
        self._arrow(qp, p2, ux, uy)
        mid = QPointF((p1.x() + p2.x()) / 2.0, (p1.y() + p2.y()) / 2.0)
        self._dim_label(qp, mid, txt, -90.0 if vertical else 0.0)

    def _plan_dims(self, qp, f, d):
        p, r = d.p, d.r
        fnt = QFont("Segoe UI", 8)
        fnt.setPixelSize(DIM_FONT_PX)
        fnt.setBold(True)
        qp.setFont(fnt)
        feats = [("BOTTOM", d.R0), ("TOP OF EMB.", d.R_top_in), ("OVERALL", d.toe)]
        ox0, oy0, ox1, oy1 = self._bbox(d.toe)
        top_s = f(0.0, oy1).y()            # screen y of the outermost top edge
        left_s = f(ox0, 0.0).x()           # screen x of the outermost left edge
        for i, (name, pts) in enumerate(feats):
            x0, y0, x1, y1 = self._bbox(pts)
            yl = top_s - 20 - DIM_TIER * i
            a, b = f(x0, y1), f(x1, y1)
            self._dim_linear(qp, QPointF(a.x(), yl), QPointF(b.x(), yl), a, b,
                             "%s  %.1f'" % (name, x1 - x0), False)
            xl = left_s - 20 - DIM_TIER * i
            a, b = f(x0, y1), f(x0, y0)
            self._dim_linear(qp, QPointF(xl, a.y()), QPointF(xl, b.y()), a, b,
                             "%s  %.1f'" % (name, y1 - y0), True)

        # embankment top width, across the crest on the low (-y) side
        ix0, iy0, ix1, iy1 = self._bbox(d.R_top_in)
        cx0, cy0, cx1, cy1 = self._bbox(d.crest_out)
        xm = ix0 + 0.3 * (ix1 - ix0)
        a, b = f(xm, iy0), f(xm, cy0)
        col = QColor(tc(DIM_COLOR))
        qp.setPen(QPen(col, 1.1))
        qp.drawLine(a, b)
        self._arrow(qp, a, 0.0, -1.0)
        self._arrow(qp, b, 0.0, 1.0)
        tip = f(xm, oy0)
        qp.setPen(QPen(col, 0.8, Qt.DotLine))
        qp.drawLine(b, QPointF(tip.x(), tip.y() + 12))
        self._dim_label(qp, QPointF(tip.x(), tip.y() + 24), "TOP WIDTH  %.1f'" % p["top_w"])

        # safety bench width, same side further along
        if d.has_bench:
            bx0_, by0_, bx1_, by1_ = self._bbox(d.bench_in)
            ox0b, oy0b, ox1b, oy1b = self._bbox(d.bench_out)
            xb = ix0 + 0.65 * (ix1 - ix0)
            a, b = f(xb, by0_), f(xb, oy0b)
            qp.setPen(QPen(col, 1.1))
            qp.drawLine(a, b)
            self._arrow(qp, a, 0.0, -1.0)
            self._arrow(qp, b, 0.0, 1.0)
            tipb = f(xb, oy0)
            qp.setPen(QPen(col, 0.8, Qt.DotLine))
            qp.drawLine(b, QPointF(tipb.x(), tipb.y() + 12))
            self._dim_label(qp, QPointF(tipb.x(), tipb.y() + 24), "BENCH  %.1f'  @ El. %.2f" % (p["bench_w"], d.z_bench))

        # corner radii (floor and top of embankment share the fillet centre)
        rf = float(r.get("corner_r", 0.0) or 0.0)
        if rf > 0.05:
            rt = rf + p["m_in"] * (d.z_top - d.z_out)
            bx0, by0, bx1, by1 = self._bbox(d.R0)
            cen = (bx1 - rf, by0 + rf)            # lower-right corner of the floor
            ang = math.radians(-45.0)
            c = f(*cen)
            pf = f(cen[0] + rf * math.cos(ang), cen[1] + rf * math.sin(ang))
            pt_ = f(cen[0] + rt * math.cos(ang), cen[1] + rt * math.sin(ang))
            qp.setPen(QPen(col, 1.0))
            qp.drawLine(c, pt_)
            qp.setBrush(col)
            qp.drawEllipse(c, 2.0, 2.0)
            L = math.hypot(pt_.x() - c.x(), pt_.y() - c.y()) or 1.0
            ux, uy = (pt_.x() - c.x()) / L, (pt_.y() - c.y()) / L
            self._arrow(qp, pf, ux, uy)
            self._arrow(qp, pt_, ux, uy)
            self._dim_label(qp, QPointF(pf.x() - 44 * ux, pf.y() - 18), "R %.1f'" % rf)
            self._dim_label(qp, QPointF(pt_.x() + 34 * ux, pt_.y() + 16 * uy + 6), "R %.1f'" % rt)

    def _section(self, qp, d):
        p = d.p
        prof = d.section_profile()
        xs = [q[0] for q in prof] + [d.x_end + 25]
        zs = [q[1] for q in prof] + [p["inv_in"] - p["base_t"] - 1, d.z_top + 1.5]
        f = self._fit(xs, zs, equal=False)
        xl, xr = min(xs), max(xs)
        n_s = 120 if d.tin is not None else 1
        gpts = [f(xl + (xr - xl) * i / n_s, d.zg(xl + (xr - xl) * i / n_s, 0)) for i in range(n_s + 1)]
        qp.setPen(QPen(QColor(tc("#6E7681")), 1, Qt.DashLine))
        qp.drawPolyline(QPolygonF(gpts))
        for z, col, lab in ((p["z_100"], "#235FC8", "Q100"), (p["z_des"], "#4696DC", "Design"), (p["z_wq"], "#78C8EB", "WQ")):
            wp = d.water_poly(z)
            if len(wp) >= 3:
                x1 = min(q[0] for q in wp)
                x2 = max(q[0] for q in wp)
                qp.setPen(QPen(QColor(col), 1.5))
                qp.drawLine(f(x1, z), f(x2, z))
                qp.drawText(f(x1, z) + QPointF(4, -3), "%s %.2f" % (lab, z))
        path = QPainterPath()
        path.moveTo(f(prof[0][0], prof[0][1]))
        for q in prof[1:]:
            path.lineTo(f(q[0], q[1]))
        qp.setPen(QPen(QColor(tc("#7EE787")), 2))
        qp.setBrush(Qt.NoBrush)
        qp.drawPath(path)
        t = d.riser_t
        lo = d.riser_li + 2 * t
        x0 = d.riser_x - lo / 2
        qp.setPen(QPen(QColor(tc("#F0F6FC")), 1))
        qp.setBrush(QBrush(QColor(tc("#B1BAC4"))))
        for (a, b) in ((x0, x0 + t), (x0 + lo - t, x0 + lo)):
            pts = [f(a, p["inv_in"]), f(b, p["inv_in"]), f(b, p["z_riser"]), f(a, p["z_riser"])]
            qp.drawPolygon(QPolygonF(pts))
        if p["trash_rack"] and d.circ:
            rk = d.rack
            R = max(rk["A"] / 24.0, lo / 2 + 0.06)
            zr, hD = p["z_riser"], rk["D"] / 12.0
            qp.setPen(QPen(QColor(tc("#8B949E")), 1))
            qp.setBrush(Qt.NoBrush)
            qp.drawPolygon(QPolygonF([f(d.riser_x - R, zr - rk["C"] / 12.0), f(d.riser_x + R, zr - rk["C"] / 12.0),
                                      f(d.riser_x + R, zr + hD), f(d.riser_x - R, zr + hD)]))
            qp.setPen(QPen(QColor(tc("#F0F6FC")), 1))
            qp.setBrush(QBrush(QColor(tc("#B1BAC4"))))
        bp = p["base_proj"]
        qp.drawPolygon(QPolygonF([f(x0 - bp, p["inv_in"] - p["base_t"]), f(x0 + lo + bp, p["inv_in"] - p["base_t"]),
                                  f(x0 + lo + bp, p["inv_in"]), f(x0 - bp, p["inv_in"])]))
        qp.setBrush(QBrush(QColor(214, 212, 204, 160)))
        qp.drawPolygon(QPolygonF([f(d.x_start, p["inv_in"]), f(d.x_end, d.inv_out), f(d.x_end, d.inv_out + d.OD), f(d.x_start, p["inv_in"] + d.OD)]))
        qp.setPen(QPen(QColor(tc("#F85149")), 1, Qt.DashLine))
        qp.drawLine(f(xl, d.z_top), f(xr, d.z_top))
        qp.drawText(f(xr, d.z_top) + QPointF(-90, -3), "Top %.2f" % d.z_top)
        if d.z_sp is not None:
            qp.setPen(QPen(QColor(tc("#D29922")), 1, Qt.DashLine))
            qp.drawLine(f(xl, d.z_sp), f(xr, d.z_sp))
            qp.drawText(f(xr, d.z_sp) + QPointF(-120, -3), "Aux. spillway %.2f" % d.z_sp)
        qp.setPen(QColor(tc("#8B949E")))
        qp.setFont(QFont("Segoe UI", 8))
        qp.drawText(10, 16, "SECTION along basin axis through riser & barrel (vertical exaggeration)")
        self._section_berm_dims(qp, f, d, prof)
        self._zoom_note(qp)

    def _section_berm_dims(self, qp, f, d, prof):
        """Horizontal dimensions on the flat berms of the section: embankment crest and safety bench."""
        levels = [(d.z_top, "TOP")]
        if d.has_bench:
            levels.append((d.z_bench, "BENCH"))
        fnt = QFont("Segoe UI", 8)
        fnt.setPixelSize(13)
        fnt.setBold(True)
        qp.setFont(fnt)
        col = QColor(tc(DIM_COLOR))
        for i in range(1, len(prof)):
            (xa, za), (xb, zb) = prof[i - 1], prof[i]
            if abs(zb - za) > 0.02 or abs(xb - xa) < 0.5:
                continue
            lab = next((n for (z, n) in levels if abs(za - z) < 0.02), None)
            if lab is None:
                continue
            a, b = f(min(xa, xb), za), f(max(xa, xb), za)
            below = (lab == "BENCH")      # keep clear of the water-surface labels above the bench
            yl = a.y() + 22 if below else a.y() - 22
            qp.setPen(QPen(col, 0.8))
            for pt in (a, b):
                if below:
                    qp.drawLine(QPointF(pt.x(), pt.y() + 3), QPointF(pt.x(), yl + 4))
                else:
                    qp.drawLine(QPointF(pt.x(), pt.y() - 3), QPointF(pt.x(), yl - 4))
            qp.setPen(QPen(col, 1.1))
            pa, pb = QPointF(a.x(), yl), QPointF(b.x(), yl)
            qp.drawLine(pa, pb)
            if pb.x() - pa.x() > 14:
                self._arrow(qp, pa, -1.0, 0.0, 7.0)
                self._arrow(qp, pb, 1.0, 0.0, 7.0)
            else:   # too short for inside arrows - point in from outside
                self._arrow(qp, pa, 1.0, 0.0, 7.0)
                self._arrow(qp, pb, -1.0, 0.0, 7.0)
                qp.setPen(QPen(col, 1.1))
                qp.drawLine(QPointF(pa.x() - 12, yl), pa)
                qp.drawLine(pb, QPointF(pb.x() + 12, yl))
            self._dim_label(qp, QPointF((pa.x() + pb.x()) / 2.0, yl + (13 if below else -13)), "%s %.1f'" % (lab, abs(xb - xa)))

class TablePreview(QWidget):
    """Draws the calculation table exactly as laid out for the drawing."""

    def __init__(self, parent=None):
        super(TablePreview, self).__init__(parent)
        self.data = None
        self.setMinimumHeight(260)

    def set_design(self, d):
        try:
            self.data = calc_table_layout(d) if d is not None else None
        except Exception:
            self.data = None
        self.update()

    def paintEvent(self, ev):
        qp = QPainter(self)
        self.paint_to(qp)
        qp.end()

    def paint_to(self, qp):
        qp.setRenderHint(QPainter.Antialiasing)
        qp.setRenderHint(QPainter.TextAntialiasing)
        qp.fillRect(QRectF(0, 0, self.width(), self.height()), QColor(tc("#0D1117")))
        if not self.data:
            return
        prims, W, H = self.data
        sc = min((self.width() - 24) / W, (self.height() - 24) / H)
        ox, oy = (self.width() - W * sc) / 2.0, (self.height() - H * sc) / 2.0

        def X(u):
            return ox + u * sc

        def Y(v):
            return oy + v * sc
        for pr in prims:
            if pr[0] == "rect":
                (x0, y0, x1, y1, fill, edge, rad) = pr[1:]
                path = QPainterPath()
                path.addRoundedRect(QRectF(X(x0), Y(y0), (x1 - x0) * sc, (y1 - y0) * sc), rad * sc, rad * sc)
                qp.setPen(QPen(QColor(*edge), 0.8) if edge else Qt.NoPen)
                qp.setBrush(QBrush(QColor(*fill)) if fill else Qt.NoBrush)
                qp.drawPath(path)
            elif pr[0] == "line":
                (x0, y0, x1, y1, rgb, wt) = pr[1:]
                qp.setPen(QPen(QColor(*rgb), 0.6 + 0.6 * wt))
                qp.drawLine(QPointF(X(x0), Y(y0)), QPointF(X(x1), Y(y1)))
            else:
                (x, y, txt, size, rgb, jt, bold) = pr[1:]
                px = size * sc / 0.72          # MicroStation text height ~ cap height
                if px < 2.0:
                    continue
                f = QFont("Arial")
                f.setPixelSize(max(1, int(round(px))))
                f.setBold(bool(bold))
                qp.setFont(f)
                qp.setPen(QColor(*rgb))
                wbox = 4000.0
                al = {"L": Qt.AlignLeft, "C": Qt.AlignHCenter, "R": Qt.AlignRight}[jt] | Qt.AlignVCenter
                x0 = X(x) - (0 if jt == "L" else (wbox / 2.0 if jt == "C" else wbox))
                qp.drawText(QRectF(x0, Y(y) - px, wbox, 2 * px), al, txt)


class MainWindow(QWidget):
    def __init__(self):
        super(MainWindow, self).__init__()
        self.setObjectName("root")
        self.setWindowTitle("%s  \u2014  by %s  (build %s)" % (APP_TITLE, APP_AUTHOR, BUILD_DATE))
        try:
            import base64
            ico = QPixmap()
            ico.loadFromData(base64.b64decode("".join(VDOT_ICON_PNG_B64)), "PNG")
            self.setWindowIcon(QIcon(ico))
        except Exception:
            pass
        load_theme()
        self.setStyleSheet(theme_qss())
        self.setWindowFlags(Qt.Window | Qt.WindowTitleHint | Qt.WindowSystemMenuHint |
                            Qt.WindowMinMaxButtonsHint | Qt.WindowCloseButtonHint)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.setMinimumSize(940, 560)
        self.w = {}
        self.design = None
        self.history = []      # list of element-id lists for undo
        self.tin = None        # GroundTIN from picked AOI + contours
        self.aoi_area = None   # sq ft of the picked area-of-interest shape
        self._pick_tool = None
        self._pt_tool = None
        self.last_basin_id = None
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.recompute)
        self._themed = []      # (label, dark-theme hex) pairs recoloured on theme change
        self._build()
        self.apply_theme()
        self._restore_geometry()

    # -------------------------------------------------------------- widgets
    def dspin(self, key, lo, hi, dec=2, step=0.5, suffix=""):
        sb = QDoubleSpinBox()
        sb.setRange(lo, hi)
        sb.setDecimals(dec)
        sb.setSingleStep(step)
        sb.setValue(DEFAULTS[key])
        if suffix:
            sb.setSuffix(" " + suffix)
        sb.setKeyboardTracking(False)
        sb.valueChanged.connect(self.schedule)
        self.w[key] = sb
        return sb

    def ispin(self, key, lo, hi, suffix=""):
        sb = QSpinBox()
        sb.setRange(lo, hi)
        sb.setValue(int(DEFAULTS[key]))
        if suffix:
            sb.setSuffix(" " + suffix)
        sb.valueChanged.connect(self.schedule)
        self.w[key] = sb
        return sb

    def combo(self, key, items):
        cb = QComboBox()
        cb.addItems(items)
        cb.setCurrentText(DEFAULTS[key])
        cb.currentTextChanged.connect(self.schedule)
        self.w[key] = cb
        return cb

    def lineedit(self, key, placeholder=""):
        le = QLineEdit(str(DEFAULTS[key]))
        le.setPlaceholderText(placeholder)
        self.w[key] = le
        return le

    def _border_row(self):
        row = QWidget()
        h = QHBoxLayout(row)
        h.setContentsMargins(0, 0, 0, 0)
        le = self.lineedit("sh_border", "%s beside the script" % SHEET_BORDER_FILE)
        b = QPushButton("\u2026")
        b.setFixedWidth(32)
        b.setToolTip("Browse for the VDOT plan-sheet border DGN")

        def browse():
            fn, _ = QFileDialog.getOpenFileName(self, "VDOT plan-sheet border DGN", le.text() or "", "MicroStation DGN (*.dgn)")
            if fn:
                le.setText(fn)
        b.clicked.connect(browse)
        h.addWidget(le, 1)
        h.addWidget(b)
        return row

    def check(self, key, text):
        c = QCheckBox(text)
        c.setChecked(bool(DEFAULTS[key]))
        c.toggled.connect(self.schedule)
        self.w[key] = c
        return c

    def group(self, title, rows):
        g = QGroupBox(title)
        fl = QFormLayout(g)
        fl.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
        fl.setHorizontalSpacing(12)
        fl.setVerticalSpacing(6)
        for r in rows:
            if isinstance(r, tuple):
                lab = QLabel(r[0])
                lab.setToolTip(r[2] if len(r) > 2 else "")
                r[1].setToolTip(r[2] if len(r) > 2 else "")
                fl.addRow(lab, r[1])
            else:
                fl.addRow(r)
        return g

    def page(self, groups):
        inner = QWidget()
        inner.setObjectName("scrollInner")
        v = QVBoxLayout(inner)
        v.setContentsMargins(6, 6, 6, 6)
        for g in groups:
            v.addWidget(g)
        v.addStretch(1)
        sa = QScrollArea()
        sa.setWidgetResizable(True)
        sa.setWidget(inner)
        sa.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        sa.viewport().setAutoFillBackground(False)
        return sa

    def _build(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 12, 16, 12)
        root.setSpacing(10)

        # header: navy VDOT banner with orange accent rule (matches the placed calc table)
        banner = QFrame()
        banner.setObjectName("banner")
        hdr = QHBoxLayout(banner)
        hdr.setContentsMargins(12, 8, 12, 8)
        tl = QVBoxLayout()
        logo = QLabel()
        pm = logo_pixmap(180, 57, self.devicePixelRatioF() if hasattr(self, "devicePixelRatioF") else 1.0)
        if pm is not None:
            logo.setPixmap(pm)
        else:
            logo.setText("VDOT")
            logo.setObjectName("title")
        logo.setFixedSize(182, 58)
        logo.setAlignment(Qt.AlignCenter)
        logo.setToolTip("%s\nCreated by %s  \u00B7  Build %s" % (APP_TITLE, APP_AUTHOR, BUILD_DATE))
        hdr.addWidget(logo, 0, Qt.AlignTop)
        hdr.addSpacing(6)
        t = QLabel(APP_TITLE)
        t.setObjectName("title")
        st = QLabel("%s  \u00B7  Sec. 11.6.4 Embankment  \u00B7  11.6.5 Grading  \u00B7  11.7.6.3 Outlet works  \u00B7  Std. SWM-1 / SWM-DR / PE-1" % REF_MANUAL)
        st.setObjectName("subtitle")
        cr = QLabel("Created by <b>%s</b>  \u00B7  Build date %s" % (APP_AUTHOR, BUILD_DATE))
        cr.setObjectName("subtitle")
        st.setToolTip(st.text())
        for lab in (t, st, cr):
            self._shrinkable(lab)
        tl.addWidget(t)
        tl.addWidget(st)
        tl.addWidget(cr)
        hdr.addLayout(tl, 1)
        self.chips = {}
        for s in (PASS, WARN, FAIL):
            c = QLabel("0 " + s)
            c.setObjectName("chip")
            c.setCursor(Qt.PointingHandCursor)
            c.setToolTip("Show only the %s checks on the Compliance tab" % s)
            c.mousePressEvent = (lambda ev, st=s: self.show_compliance(st))
            self.chips[s] = c
            hdr.addWidget(c)
        mode = QLabel("  MicroStation connected" if HAVE_MSTN else "  Preview mode (MicroStation not detected)")
        mode.setStyleSheet("color: %s; font-weight: 600;" % ("#7EE787" if HAVE_MSTN else "#F2C94C"))
        mode.setToolTip(mode.text().strip())
        self._shrinkable(mode)
        hdr.addWidget(mode, 1)
        self.b_theme = QPushButton()
        self.b_theme.setObjectName("themeBtn")
        self.b_theme.setCursor(Qt.PointingHandCursor)
        self.b_theme.setToolTip("Switch between light and dark mode")
        self.b_theme.clicked.connect(self.toggle_theme)
        hdr.addWidget(self.b_theme)
        root.addWidget(banner)

        split = QSplitter(Qt.Horizontal)

        # ---------------- left: inputs
        tabs = QTabWidget()
        self.tabs = tabs
        self.b_origin = QPushButton("\u2316  Pick Origin Point")
        self.b_origin.setToolTip("Click a point in a MicroStation view to place the basin origin (outlet-end centre of the floor). "
                                 "No AOI shape is needed; reset cancels.")
        self.b_origin.clicked.connect(self.pick_origin)
        self.b_origin.setEnabled(HAVE_MSTN)
        place_grp = self.group("Placement && units", [
            ("Basin origin X", self.dspin("x0", -1e8, 1e8, 3, 10.0, "ft"), "Set automatically by the AOI pick; edit to nudge"),
            ("Basin origin Y", self.dspin("y0", -1e8, 1e8, 3, 10.0, "ft")),
            ("Flow axis rotation", self.dspin("rotation", -360, 360, 2, 5.0, "\u00B0"), "Direction of local +X (toward the dam / outlet)"),
            ("Design-file units", self.combo("units", UNIT_CHOICES)),
            ("", self.b_origin),
        ])
        b_save = QPushButton("Save Design\u2026")
        b_save.setToolTip("Save every input on all tabs to a .json design file")
        b_save.clicked.connect(self.save_design)
        b_load = QPushButton("Load Design\u2026")
        b_load.setToolTip("Load inputs from a .json design file (contours / TIN are not stored - pick the AOI again)")
        b_load.clicked.connect(self.load_design)
        b_reset = QPushButton("Reset Defaults")
        b_reset.setToolTip("Return every input to its default value")
        b_reset.clicked.connect(self.reset_defaults)
        io_row = QWidget()
        io_l = QHBoxLayout(io_row)
        io_l.setContentsMargins(0, 0, 0, 0)
        for b in (b_save, b_load, b_reset):
            io_l.addWidget(b)
        io_grp = QGroupBox("Design file")
        QVBoxLayout(io_grp).addWidget(io_row)
        tabs.addTab(self.page([
            self._ground_group(),
            place_grp,
            self.group("Existing ground (planar)", [
                ("Ground El. at basin centre", self.dspin("z_eg", -1000, 30000, 2, 0.5, "ft")),
                ("Ground slope toward outlet", self.dspin("gx", -30, 30, 2, 0.5, "%"), "Positive = ground falls toward the dam / outlet"),
                ("Cross slope (falls to +Y)", self.dspin("gy", -30, 30, 2, 0.5, "%")),
            ]),
            io_grp,
        ]), "Site")

        tabs.addTab(self.page([
            self.group("Basin type & floor", [
                ("Facility type", self.combo("basin_type", BASIN_TYPES)),
                ("Bottom length (L)", self.dspin("L", 20, 2000, 1, 5, "ft")),
                ("Bottom width at outlet", self.dspin("W", 5, 1000, 1, 2, "ft")),
                ("Inlet / outlet width ratio", self.dspin("inlet_ratio", 0.2, 1.0, 2, 0.05), "Wedge shape - wider at the outlet (Sec. 11.6.5)"),
                ("Floor corner radius", self.dspin("corner_r", 0.0, 500.0, 1, 1.0, "ft"),
                 "0 = sharp corners. Radius grows with each offset up the slopes (R + m x h), keeping slopes uniform"),
                ("Arc segments per corner", self.ispin("corner_seg", 1, 32), "Facets used to approximate each rounded corner"),
                ("Bottom El. at outlet", self.dspin("z_bot", -1000, 30000, 2, 0.1, "ft")),
                ("Bottom slope", self.dspin("s_bot", 0.0, 10.0, 2, 0.1, "%"), "Dry basins 0.5% - 2%"),
                ("Permanent pool El. (wet)", self.dspin("z_pool", -1000, 30000, 2, 0.1, "ft")),
            ]),
            self.group("Side slopes", [
                ("Interior slope", self.dspin("m_in", 1.0, 10.0, 1, 0.5, "H:1V")),
                ("Exterior slope", self.dspin("m_ex", 1.0, 10.0, 1, 0.5, "H:1V")),
                self.check("geotech_ok", "Geotechnical / structural approval for slopes steeper than 3:1 (2:1 max)"),
            ]),
            self.group("Safety bench", [
                self.check("bench", "Provide safety bench (ledge)"),
                ("Bench elevation", self.dspin("z_bench", -1000, 30000, 2, 0.1, "ft")),
                ("Bench width", self.dspin("bench_w", 2, 30, 1, 1, "ft")),
            ]),
        ]), "Basin")

        tabs.addTab(self.page([
            self.group("Embankment", [
                ("Top width", self.dspin("top_w", 4, 50, 1, 1, "ft"), "Minimum 10 ft (Sec. 11.6.4)"),
                ("Top El. override (0 = auto)", self.dspin("z_top_override", 0, 30000, 2, 0.1, "ft"), "Auto = 100-yr WSEL + required freeboard"),
                self.check("soils_ok", "Fill / foundation soils ML or CL (A-4 or finer) verified"),
                self.check("stability_ok", "Seepage & slope stability analysis complete (FS \u2265 1.5)"),
            ]),
            self.group("Cutoff / core trench", [
                self.check("trench", "Provide cutoff trench under the embankment centreline"),
                ("Trench depth", self.dspin("trench_d", 1, 20, 1, 0.5, "ft"), "Undercut minimum 4 ft (Sec. 11.6.4)"),
                ("Trench bottom width", self.dspin("trench_bw", 2, 20, 1, 0.5, "ft")),
            ]),
        ]), "Embankment")

        tabs.addTab(self.page([
            self.group("Water surface elevations (from routing)", [
                ("WQ volume WSEL", self.dspin("z_wq", -1000, 30000, 2, 0.1, "ft")),
                ("Design storm (Q2/Q10) WSEL", self.dspin("z_des", -1000, 30000, 2, 0.1, "ft"), "Storage WSEL used to set the auxiliary spillway crest"),
                ("100-yr peak WSEL", self.dspin("z_100", -1000, 30000, 2, 0.1, "ft")),
                ("100-yr peak inflow Q100", self.dspin("q100", 0, 100000, 1, 5, "cfs")),
            ]),
            self.group("Emergency (auxiliary) spillway", [
                self.check("es", "Provide emergency spillway"),
                self.check("es_full_q100", "Size for full Q100 (principal spillway blocked)"),
                ("Freeboard with spillway", self.dspin("fb_es", 0.5, 5, 1, 0.5, "ft")),
                ("Freeboard without spillway", self.dspin("fb_noes", 0.5, 5, 1, 0.5, "ft")),
                ("Crest El. override (0 = auto)", self.dspin("z_es_override", 0, 30000, 2, 0.1, "ft"), "Auto = design-storm WSEL + 1.0 ft"),
                ("Bottom width override (0 = auto)", self.dspin("es_w_override", 0, 500, 1, 1, "ft")),
                ("Minimum bottom width", self.dspin("es_min_w", 4, 100, 1, 1, "ft")),
                ("Channel side slopes", self.dspin("m_es", 2, 6, 1, 0.5, "H:1V")),
                ("Location", self.combo("es_side", ["+Y side", "-Y side"])),
                ("Offset along side (+ = toward outlet)", self.dspin("es_offset", -1000, 1000, 1, 5, "ft"), "Place in natural ground (high side / abutment)"),
                ("Lining", self.combo("es_lining", ES_LININGS)),
            ]),
        ]), "Hydraulics")

        tabs.addTab(self.page([
            self.group("Riser - VDOT Std. SWM-1 / SWM-DR", [
                ("Riser type", self.combo("riser_shape", RISER_SHAPES), "Rectangular Std. SWM-1 box or circular Std. SWM-DR riser"),
                ("Circular riser I.D.", self.combo("riser_id", RISER_DIAS), "Std. SWM-DR sizes; O.D. and trash rack from the standard tables"),
                ("Inside length", self.dspin("riser_li", 2, 12, 2, 0.5, "ft")),
                ("Inside width", self.dspin("riser_wi", 2, 12, 2, 0.5, "ft")),
                ("Wall thickness", self.dspin("riser_t", 0.33, 2, 3, 0.083, "ft")),
                ("Riser crest El.", self.dspin("z_riser", -1000, 30000, 2, 0.1, "ft")),
                ("Base slab thickness", self.dspin("base_t", 0.5, 5, 2, 0.25, "ft")),
                ("Base slab projection", self.dspin("base_proj", 0, 5, 2, 0.25, "ft")),
                ("WQ orifice diameter", self.dspin("wq_orifice_in", 0.5, 24, 2, 0.25, "in")),
                self.check("trash_rack", "Trash rack (WQ orifice cage + riser top rack)"),
                ("Trash rack material", self.combo("rack_mat", RACK_MATS),
                 "Circular risers: HDPE or galvanized steel rack per Std. SWM-DR (A-E dimensions, 8 adhesive bolts on E)"),
                self.check("anti_vortex", "Anti-vortex plate assembly on top of riser (when specified on plans)"),
            ]),
            self.group("Barrel - RCP", [
                ("Pipe material / joints", self.combo("pipe_mat", PIPE_MATERIALS)),
                ("Inside diameter", self.ispin("barrel_d_in", 12, 108, "in")),
                ("Invert at riser", self.dspin("inv_in", -1000, 30000, 2, 0.1, "ft")),
                ("Slope", self.dspin("barrel_s", 0.1, 10, 2, 0.1, "%")),
                self.check("cradle", "Full-length concrete cradle (Std. SWM-DR)"),
                ("Cradle side clearance", self.dspin("cradle_side", 0.25, 3, 2, 0.25, "ft")),
                ("Cradle thickness below pipe", self.dspin("cradle_base", 0.25, 3, 2, 0.25, "ft")),
            ]),
            self.group("Seepage control & outlet protection", [
                ("Seepage control", self.combo("seepage", SEEPAGE_TYPES)),
                ("Number of collars (0 = auto)", self.ispin("n_collars", 0, 20)),
                ("Collar projection", self.dspin("collar_p", 0.5, 6, 2, 0.25, "ft")),
                ("Collar thickness", self.dspin("collar_t", 0.5, 3, 2, 0.25, "ft")),
                self.check("apron", "Riprap outlet apron + spillway exit apron"),
                ("Riprap thickness", self.dspin("apron_t", 0.5, 4, 2, 0.25, "ft")),
            ]),
        ]), "Outlet Works")

        tabs.addTab(self.page([
            self.group("Water quality", [
                self.check("forebay", "Sediment forebay (stone berm at inlet end)"),
                ("Forebay berm height", self.dspin("fb_berm_h", 0.5, 4, 2, 0.25, "ft")),
            ]),
            self.group("Display", [
                self.check("water", "Model water surfaces (WQ, design, 100-yr, permanent pool)"),
                self.check("levels_off", "Turn levels off after placing: " + ", ".join(LEVELS_OFF)),
                self.check("item_type", "Attach item types (library '%s'): '%s' (elevation only) on the proposed contour lines; "
                           "the WQ / design / 100-yr water surfaces and the cutoff trench get their own types with only their own values" % (ITEM_LIB, CONTOUR_ITEM_TYPE)),
            ]),
            self._level_group(),
            self.group("Proposed contours", [
                self.check("contours", "Create proposed-grade contours with elevation labels"),
                ("Contour interval", self.dspin("ct_int", 0.1, 10.0, 2, 0.5, "ft")),
                ("Major contour every", self.ispin("ct_major", 1, 20), "Major contours are labeled; all contours are ByLevel on %s" % LV_PROP),
                ("Labels", self.combo("ct_label", CT_LABEL_MODES)),
                ("Text height", self.dspin("ct_text_h", 0.1, 50.0, 2, 0.5, "ft"), "e.g. 2 ft reads at 1\" = 20' ~ 0.1\" plotted"),
                ("Label spacing", self.dspin("ct_label_sp", 10.0, 2000.0, 0, 10.0, "ft"), "Distance between repeated labels on one contour"),
                self.check("ct_exist", "Existing-ground contours within the basin footprint (%s, needs contours in file TIN)" % LV_EXIST),
            ]),
            self.group("Calculation table", [
                ("Table text height", self.dspin("tbl_text_h", 0.1, 50.0, 2, 0.5, "ft"), "Body text height; the table scales with it (level %s)" % LV_TEXT),
                self.check("tbl_checks", "Include VDOT compliance checks"),
                self.check("tbl_storage", "Include stage-storage table"),
            ]),
        ]), "Options")

        tabs.addTab(self.page([
            self.group("Sheet", [
                ("Basin no.", self.lineedit("sh_basin_no", "1"), "Used in SWM BASIN #n DETAIL SHEET, plan and section titles"),
                ("Sheet size", self.combo("sh_size", SHEET_SIZES), "PDF page size; the sheet is drawn full size (35\" x 23\") and fitted"),
                ("Output", self.combo("sh_output", SHEET_OUTPUTS),
                 "The DGN sheet model is created in the active file (MicroStation only); the PDF is written next to the file you choose"),
                ("Border DGN", self._border_row(),
                 "VDOT plan-sheet border copied into the DGN sheet model. Blank = %s beside the script; "
                 "a built-in copy of the border is drawn when it is not found (always used for the PDF)" % SHEET_BORDER_FILE),
            ]),
            self.group("Title block", [
                ("Route", self.lineedit("sh_route", "e.g. 81")),
                ("Project", self.lineedit("sh_project", "e.g. 0081-095-094, C501")),
                ("Sheet no.", self.lineedit("sh_sheet_no", "e.g. 2D(2)")),
            ]),
            self.group("Header", [
                ("Project manager", self.lineedit("sh_pm")),
                ("Surveyed by, date", self.lineedit("sh_survey")),
                ("Design by", self.lineedit("sh_design")),
                ("Subsurface utility by, date", self.lineedit("sh_sue")),
            ]),
            self.group("Contents", [QLabel(
                "Plan (proposed + existing contours, embankment, riser, barrel, emergency spillway, outlet protection, "
                "section cuts, north arrow, auto scale), Sections A-A and B-B with WQV / design (10-yr) / 100-yr water "
                "surfaces and leaders, basin data table with the Ch. 11 check summary, legend, notes and scale bars. "
                "DGN elements go on %s / %s and the HYD_SWM levels (ByLevel)." % (LV_SHEET, LV_SHEET_GRID))]),
        ]), "Plan Sheet")
        tabs.setMinimumWidth(360)
        self._style_tabs(tabs)
        split.addWidget(tabs)
        for k in ("z_top_override", "z_es_override", "es_w_override", "n_collars"):
            self.w[k].setSpecialValueText("Auto")       # shown while the value is 0 (= computed)

        # ---------------- right: results
        right = QTabWidget()
        self.right = right
        self.plan = PreviewWidget("plan")
        self.sect = PreviewWidget("section")
        self.dimplan = PreviewWidget("dims")
        right.addTab(self.plan, "Preview")
        right.addTab(self.sect, "Cross Section")
        dv = QWidget()
        dvl = QVBoxLayout(dv)
        dvl.setContentsMargins(4, 4, 4, 4)
        dsp = QSplitter(Qt.Horizontal)
        dsp.addWidget(self.dimplan)
        self.dimtab = QTableWidget(0, 3)
        self.dimtab.setHorizontalHeaderLabels(["Dimension", "Length (ft)", "Width (ft)"])
        self.dimtab.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.dimtab.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.dimtab.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.dimtab.verticalHeader().setVisible(False)
        self.dimtab.verticalHeader().setDefaultSectionSize(30)
        self.dimtab.setWordWrap(False)
        self.dimtab.setMinimumWidth(300)
        self.dimtab.setEditTriggers(QTableWidget.DoubleClicked | QTableWidget.EditKeyPressed | QTableWidget.AnyKeyPressed)
        self.dimtab.itemChanged.connect(self._dim_edited)
        self._dim_filling = False
        dimbox = QWidget()
        dbl = QVBoxLayout(dimbox)
        dbl.setContentsMargins(0, 0, 0, 0)
        dbl.setSpacing(2)
        self.dimhint = QLabel("\u270E  Double-click a highlighted value to edit it. Bottom / Top of embankment / Crest / Overall "
                              "sizes solve the basin floor length (L) and outlet width (W); top width, bench and radii update their inputs.")
        self.dimhint.setWordWrap(True)
        self._themed.append((self.dimhint, "#8B949E"))
        dbl.addWidget(self.dimhint)
        dbl.addWidget(self.dimtab)
        dsp.addWidget(dimbox)
        dsp.setStretchFactor(0, 3)
        dsp.setStretchFactor(1, 2)
        dsp.setChildrenCollapsible(False)
        dvl.addWidget(dsp)
        right.addTab(dv, "Dimensions")
        self.compliance = QTextBrowser()
        self.compliance.setOpenExternalLinks(False)
        self.compliance.setOpenLinks(False)
        self.compliance.anchorClicked.connect(self._compliance_link)
        self._cfilter = None
        self._fixes, self._fixes_vals = {}, None      # check title -> verified fix suggestions (for _fixes_vals)
        right.addTab(self.compliance, "Compliance")
        self.summary = QTableWidget(0, 2)
        self.summary.setHorizontalHeaderLabels(["Item", "Value"])
        self.summary.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.summary.horizontalHeader().setStretchLastSection(True)
        self.summary.verticalHeader().setVisible(False)
        self.summary.setEditTriggers(QTableWidget.NoEditTriggers)
        right.addTab(self.summary, "Summary")
        self.storage = QTableWidget(0, 3)
        self.storage.setHorizontalHeaderLabels(["Elevation (ft)", "Area (sf)", "Storage (cf)"])
        self.storage.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.storage.verticalHeader().setVisible(False)
        self.storage.setEditTriggers(QTableWidget.NoEditTriggers)
        right.addTab(self.storage, "Stage-Storage")
        self.tblprev = TablePreview()
        right.addTab(self.tblprev, "Calc Table")
        self._style_tabs(right)
        split.addWidget(right)
        split.setStretchFactor(0, 0)
        split.setStretchFactor(1, 1)
        split.setSizes([560, 940])
        root.addWidget(split, 1)

        # ---------------- footer
        ft = QHBoxLayout()
        self.status = QLabel("")
        self._scol(self.status, "#8B949E")
        ft.addWidget(self.status, 1)
        b_rep = QPushButton("Export PDF Report\u2026")
        b_rep.setToolTip("PDF with the plan, section and calculation table images plus all calculations, checks and stage-storage")
        b_rep.clicked.connect(self.export_report)
        b_sheet = QPushButton("\u25A4  Plan Sheet\u2026")
        b_sheet.setToolTip("VDOT SWM basin detail sheet (plan, sections A-A / B-B, data table) as a PDF and/or a DGN sheet model "
                           "on the VDOT border - set it up on the Plan Sheet tab")
        b_sheet.clicked.connect(self.export_plan_sheet)
        self.b_tbl = QPushButton("\u25A6  Place Calc Table")
        self.b_tbl.setToolTip("Place a calculation table in the drawing: pick its upper-left corner in a view (reset cancels)")
        self.b_tbl.clicked.connect(self.place_table)
        self.b_tbl.setEnabled(HAVE_MSTN)
        self.b_undo = QPushButton("Delete All")
        self.b_undo.setObjectName("danger")
        self.b_undo.clicked.connect(self.delete_all)
        self._update_undo()
        self.b_gen = QPushButton("Generate 3D Basin")
        self.b_gen.setObjectName("primary")
        self.b_gen.clicked.connect(self.generate)
        self.b_gen.setEnabled(HAVE_MSTN)
        b_close = QPushButton("Close")
        b_close.clicked.connect(self.close)
        for b in (b_rep, b_sheet, self.b_tbl, self.b_undo, self.b_gen, b_close):
            ft.addWidget(b)
        ft.addWidget(QSizeGrip(self), 0, Qt.AlignBottom | Qt.AlignRight)
        root.addLayout(ft)
        self._shrinkable(self.status)

    # -------------------------------------------------------------- theme
    def _scol(self, lab, hexcol):
        """Colour a label's text with a theme-aware colour (re-applied on theme change)."""
        self._themed = [(l, h) for (l, h) in self._themed if l is not lab] + [(lab, hexcol)]
        lab.setStyleSheet("color: %s;" % tc(hexcol))

    @staticmethod
    def _shrinkable(lab):
        # Long single-line labels must not set the window's minimum width; they clip instead
        lab.setSizePolicy(QSizePolicy.Ignored, lab.sizePolicy().verticalPolicy())
        lab.setMinimumWidth(0)

    def _restore_geometry(self):
        """Restore the last window size/position, clamped to the screen it lands on; else 90% of the screen."""
        scr = QApplication.primaryScreen()
        avail = scr.availableGeometry() if scr else None
        geo = None
        try:
            geo = QSettings(SETTINGS_ORG, SETTINGS_APP).value("geometry")
        except Exception:
            geo = None
        if geo is not None and self.restoreGeometry(geo):
            s = QApplication.screenAt(self.frameGeometry().center()) if hasattr(QApplication, "screenAt") else scr
            if s is not None:
                a = s.availableGeometry()
                w = min(self.width(), a.width() - 20)
                h = min(self.height(), a.height() - 40)
                self.resize(max(w, self.minimumWidth()), max(h, self.minimumHeight()))
                return
        if avail is not None:
            w = min(1600, int(avail.width() * 0.9))
            h = min(980, int(avail.height() * 0.9))
            self.resize(w, h)
            self.move(avail.x() + (avail.width() - w) // 2, avail.y() + (avail.height() - h) // 2)

    def closeEvent(self, ev):
        try:
            QSettings(SETTINGS_ORG, SETTINGS_APP).setValue("geometry", self.saveGeometry())
        except Exception:
            pass
        pump = getattr(self, "_pump", None)
        if pump is not None:
            pump.stop()
        self._timer.stop()
        super(MainWindow, self).closeEvent(ev)

    @staticmethod
    def _style_tabs(tw):
        # Size tabs with the same semibold font they are drawn with so labels are never clipped
        bar = tw.tabBar()
        f = QFont("Segoe UI", 10)
        f.setWeight(QFont.DemiBold)
        bar.setFont(f)
        bar.setElideMode(Qt.ElideNone)
        bar.setUsesScrollButtons(True)
        bar.setExpanding(False)
        tw.setDocumentMode(False)

    def apply_theme(self):
        self.setStyleSheet(theme_qss())
        for s, c in self.chips.items():
            fg, bg = (tc(x) for x in STATUS_COLORS[s])
            c.setStyleSheet("QLabel#chip { color: %s; background: %s; border: 1px solid %s; }" % (fg, bg, fg))
        for (lab, h) in self._themed:
            lab.setStyleSheet("color: %s;" % tc(h))
        self.b_theme.setText("\u2600  Light mode" if is_dark() else "\u263E  Dark mode")
        self.recompute()

    def toggle_theme(self):
        THEME["mode"] = "light" if is_dark() else "dark"
        save_theme()
        self.apply_theme()

    # -------------------------------------------------------------- logic
    def schedule(self, *a):
        self._timer.start(150)

    def values(self):
        out = {}
        for k, wd in self.w.items():
            if isinstance(wd, QDoubleSpinBox):
                out[k] = wd.value()
            elif isinstance(wd, QSpinBox):
                out[k] = int(wd.value())
            elif isinstance(wd, QComboBox):
                out[k] = wd.currentText()
            elif isinstance(wd, QCheckBox):
                out[k] = wd.isChecked()
            elif isinstance(wd, QLineEdit):
                out[k] = wd.text()
        return out

    def apply_values(self, vals):
        """Set widgets from a dict (unknown keys ignored). Returns the number of inputs applied."""
        n = 0
        for k, v in vals.items():
            wd = self.w.get(k)
            if wd is None:
                continue
            wd.blockSignals(True)
            try:
                if isinstance(wd, QDoubleSpinBox):
                    wd.setValue(float(v))
                elif isinstance(wd, QSpinBox):
                    wd.setValue(int(round(float(v))))
                elif isinstance(wd, QComboBox):
                    i = wd.findText(str(v))
                    if i < 0:
                        continue
                    wd.setCurrentIndex(i)
                elif isinstance(wd, QCheckBox):
                    wd.setChecked(bool(v))
                elif isinstance(wd, QLineEdit):
                    wd.setText(str(v))
                n += 1
            except (TypeError, ValueError):
                pass
            finally:
                wd.blockSignals(False)
        self.recompute()
        return n

    def _design_dir(self):
        return QSettings(SETTINGS_ORG, SETTINGS_APP).value("design_dir", "") or ""

    def save_design(self):
        import os
        fn, _ = QFileDialog.getSaveFileName(self, "Save SWM basin design", os.path.join(self._design_dir(), "SWM_Basin_Design.json"),
                                            "SWM design (*.json)")
        if not fn:
            return
        if not fn.lower().endswith(".json"):
            fn += ".json"
        doc = {"app": APP_TITLE, "build": BUILD_DATE, "saved": datetime.datetime.now().isoformat(timespec="seconds"),
               "inputs": self.values()}
        try:
            with open(fn, "w", encoding="utf-8") as fh:
                json.dump(doc, fh, indent=1, sort_keys=True)
        except Exception as ex:
            QMessageBox.warning(self, APP_TITLE, "Could not save the design:\n%s" % ex)
            return
        QSettings(SETTINGS_ORG, SETTINGS_APP).setValue("design_dir", os.path.dirname(fn))
        self._scol(self.status, "#3FB950")
        self.status.setText("Design saved: %s" % fn)

    def load_design(self):
        import os
        fn, _ = QFileDialog.getOpenFileName(self, "Load SWM basin design", self._design_dir(), "SWM design (*.json)")
        if not fn:
            return
        try:
            with open(fn, "r", encoding="utf-8") as fh:
                doc = json.load(fh)
            vals = doc.get("inputs", doc) if isinstance(doc, dict) else None
            if not isinstance(vals, dict):
                raise ValueError("not an SWM basin design file")
        except Exception as ex:
            QMessageBox.warning(self, APP_TITLE, "Could not load the design:\n%s" % ex)
            return
        QSettings(SETTINGS_ORG, SETTINGS_APP).setValue("design_dir", os.path.dirname(fn))
        need_aoi = str(vals.get("ground_src", "")).startswith("Contours") and self.tin is None
        if need_aoi:
            vals = dict(vals, ground_src=GROUND_SOURCES[0])     # TIN is not stored; fall back to planar ground
        n = self.apply_values(vals)
        self._scol(self.status, "#3FB950")
        self.status.setText("Loaded %d inputs from %s%s" % (n, os.path.basename(fn),
                            "  (pick the AOI again to use contours)" if need_aoi else ""))

    def reset_defaults(self):
        if QMessageBox.question(self, APP_TITLE, "Reset every input to its default value?") != QMessageBox.Yes:
            return
        self.apply_values(DEFAULTS)
        self._scol(self.status, "#8B949E")
        self.status.setText("All inputs reset to defaults.")

    def pick_origin(self):
        if not HAVE_MSTN:
            return

        def on_pick(pt):
            QTimer.singleShot(0, lambda: self._set_origin(pt))
        try:
            self._pt_tool = PointPickTool(on_pick, "SWM basin: enter origin point (reset to cancel)")
            self._pt_tool.InstallTool()
        except Exception as ex:
            self._pick_failed("Could not start the point tool: %s" % ex)
            return
        self._scol(self.status, "#39C5CF")
        self.status.setText("Click the basin origin (outlet-end floor centre) in a view (reset to cancel)\u2026")

    def _set_origin(self, pt):
        self._pt_tool = None
        if pt is None:
            self._scol(self.status, "#8B949E")
            self.status.setText("Origin pick cancelled.")
            return
        try:
            wr = MstnWriter(self.values()["units"])
            x, y = (pt[0] - wr.go.x) / wr.k, (pt[1] - wr.go.y) / wr.k
        except Exception as ex:
            self._pick_failed(str(ex))
            return
        self.apply_values({"x0": x, "y0": y})
        self._scol(self.status, "#3FB950")
        self.status.setText("Basin origin set to X %.3f, Y %.3f." % (x, y))

    # -------------------------------------------------------------- ground from contours
    def _level_group(self):
        """Live on/off switches for the water-surface levels and the origin symbol level."""
        self.lvl_checks = {}
        rows = []
        for nm in LEVEL_SWITCHES:
            cb = QCheckBox("%s  \u2014  %s" % (nm, SWM_LEVELS.get(nm, ((), 0, ""))[2]))
            cb.setChecked(True)
            cb.setEnabled(HAVE_MSTN)
            cb.toggled.connect(lambda on, n=nm: self._toggle_levels([n], on))
            self.lvl_checks[nm] = cb
            rows.append(cb)
        b_on = QPushButton("All levels on")
        b_off = QPushButton("All levels off")
        b_on.clicked.connect(lambda: self._toggle_levels(LEVEL_SWITCHES, True, sync=True))
        b_off.clicked.connect(lambda: self._toggle_levels(LEVEL_SWITCHES, False, sync=True))
        for b in (b_on, b_off):
            b.setEnabled(HAVE_MSTN)
        bw = QWidget()
        bl = QHBoxLayout(bw)
        bl.setContentsMargins(0, 0, 0, 0)
        bl.addWidget(b_on)
        bl.addWidget(b_off)
        bl.addStretch(1)
        rows.append(bw)
        self._read_level_display()
        return self.group("Level display (in MicroStation)", rows)

    def _read_level_display(self):
        if not HAVE_MSTN:
            return
        try:
            lc = ISessionMgr.GetActiveDgnFile().GetLevelCache()
            for nm, cb in self.lvl_checks.items():
                lh = lc.GetLevelByName(nm)
                cb.blockSignals(True)
                cb.setChecked(bool(lh.GetDisplay()) if lh.IsValid() else True)
                cb.blockSignals(False)
        except Exception:
            pass

    def _sync_level_checks(self, on, names=None):
        for nm in (names or LEVELS_OFF):
            cb = self.lvl_checks.get(nm)
            if cb is not None:
                cb.blockSignals(True)
                cb.setChecked(bool(on))
                cb.blockSignals(False)

    def _toggle_levels(self, names, on, sync=False):
        if not HAVE_MSTN:
            return
        try:
            lc = ISessionMgr.GetActiveDgnFile().GetLevelCache()
            n = 0
            for nm in names:
                lh = lc.GetLevelByName(nm)
                if lh.IsValid():
                    EditLevelHandle(lh).SetDisplay(bool(on))
                    n += 1
            if n:
                lc.Write()
                try:
                    PyCadInputQueue.SendKeyin("UPDATE VIEW EXTENDED")
                except Exception:
                    pass
            if sync:
                self._sync_level_checks(on, names)
            self._scol(self.status, "#3FB950" if n else "#D29922")
            self.status.setText("%s turned %s." % (", ".join(names), "on" if on else "off") if n else
                                "Level(s) not in this file yet \u2014 generate a basin first.")
        except Exception as ex:
            self._scol(self.status, "#F85149")
            self.status.setText("Level display change failed: %s" % ex)

    def _ground_group(self):
        cb = self.combo("ground_src", GROUND_SOURCES)
        le = QLineEdit(DEFAULTS["cont_filter"])
        le.setPlaceholderText("blank = any constant-elevation linework")
        self.w["cont_filter"] = le
        self.b_pick = QPushButton("\u2316  Pick AOI Shape && Read Contours")
        self.b_pick.setObjectName("primary")
        self.b_pick.clicked.connect(self.pick_aoi)
        self.b_pick.setEnabled(HAVE_MSTN)
        self.tin_info = QLabel("No contours loaded." if HAVE_MSTN else "Requires MicroStation.")
        self.tin_info.setWordWrap(True)
        self._scol(self.tin_info, "#8B949E")
        return self.group("Existing ground from contours (TIN)", [
            ("Ground source", cb, "Contours in file = triangulate contour linework inside the picked area-of-interest shape"),
            ("Contour level contains", le, "Case-insensitive level-name filter (e.g. CONT matches TOPO-CONTOUR-MAJOR). "
                                          "Active model and displayed references are searched; terrain models "
                                          "(Scalable Mesh / civil) are always read from their displayed contours."),
            ("AOI buffer", self.dspin("aoi_buffer", 0, 2000, 1, 10, "ft"), "Contours this far outside the shape are also used so catch slopes stay on the TIN"),
            ("Contour vertex spacing", self.dspin("cont_spacing", 1, 50, 1, 1, "ft"), "Contours are resampled at this spacing before triangulation"),
            ("", self.check("aoi_place", "Centre in shape, align to long axis (outlet downhill)")),
            ("Terrain model Z", self.combo("terrain_z", TERRAIN_Z_MODES),
             "As displayed = basin is built on the contours exactly where they appear in the view. "
             "Auto-correct = rescale a Scalable Mesh whose Z is stored in feet inside a metre mesh (shown 3.28x too high) "
             "to its true elevation; the basin will then sit below the displayed contours."),
            ("", self.b_pick),
            ("", self.tin_info),
        ])

    def pick_aoi(self):
        if not HAVE_MSTN:
            return
        try:
            gr = MstnGround(self.values()["units"])
        except Exception as ex:
            QMessageBox.warning(self, APP_TITLE, str(ex))
            return
        poly = gr.shape_from_selection()
        if poly:
            self.status.setText("Using the selected closed shape as the area of interest\u2026")
            QTimer.singleShot(0, lambda: self._load_ground(poly))
            return

        def on_pick(eh):
            if isinstance(eh, Exception):
                QTimer.singleShot(0, lambda: self._pick_failed(str(eh)))
                return
            try:
                pl = gr.shape_from_handle(eh)
            except Exception as ex:
                pl, err = None, str(ex)
            else:
                err = "The picked element is not a closed shape."
            if pl:
                QTimer.singleShot(0, lambda: self._load_ground(pl))
            else:
                QTimer.singleShot(0, lambda: self._pick_failed(err))
        try:
            self._pick_tool = ShapePickTool(0, on_pick)
            self._pick_tool.InstallTool()
        except Exception as ex:
            self._pick_failed("Could not start the pick tool: %s" % ex)
            return
        self._scol(self.status, "#39C5CF")
        self.status.setText("Pick the area-of-interest shape in a view (reset to cancel)\u2026")
        try:
            NotificationManager.OutputPrompt("Identify closed AOI shape for SWM basin")
        except Exception:
            pass

    def _pick_failed(self, msg):
        self._scol(self.status, "#F85149")
        self.status.setText("AOI pick: %s" % msg)

    def _load_ground(self, poly):
        vals = self.values()
        try:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            gr = MstnGround(vals["units"])
            gr.terrain_unit_fix = vals.get("terrain_z", "").startswith("Auto")
            cont, st = gr.read_contours(poly, vals["cont_filter"], vals["aoi_buffer"], vals["cont_spacing"])
            npts = sum(len(c) for c in cont)
            if npts < 3:
                raise ValueError("No contour linework found on levels containing '%s' (and no terrain model) within "
                                 "%.0f ft of the shape (searched %d model(s)/reference(s))."
                                 % (vals["cont_filter"], vals["aoi_buffer"], st["models"]))
            lv = ", ".join(st["levels"][:4]) + (" \u2026" if len(st["levels"]) > 4 else "")
            zs = st.get("terrain_zscale", 1.0)
            zd = st.get("terrain_zscale_detected", 1.0)
            if abs(zs - 1.0) > 1e-9:
                lv += " (terrain Z \u00D7%.4f unit fix)" % zs
            elif abs(zd - 1.0) > 1e-9:
                lv += " (terrain Z as displayed; true El. \u2248 \u00D7%.4f)" % zd
            tin = GroundTIN(cont, aoi=poly, source="levels: " + lv)
        except Exception as ex:
            QApplication.restoreOverrideCursor()
            self._pick_failed(str(ex))
            QMessageBox.warning(self, APP_TITLE, str(ex))
            return
        QApplication.restoreOverrideCursor()
        self.tin = tin
        area, (cx, cy) = poly_area_centroid(poly)
        self.aoi_area = abs(area)
        self._scol(self.tin_info, "#3FB950")
        self.tin_info.setText("%d contour elements \u2192 %d TIN points (%d triangles), El. %.2f \u2013 %.2f\n"
                              "AOI %.2f ac  \u00B7  %s" % (st["elements"], tin.n_pts, len(tin.tris), tin.zmin, tin.zmax,
                                                         abs(area) / 43560.0, tin.source))
        errs = st.get("errors") or []
        self.tin_info.setToolTip(("Some elements could not be read:\n" + "\n".join(errs)) if errs else "")
        if errs:
            self._scol(self.tin_info, "#D29922")
            self.tin_info.setText(self.tin_info.text() + "\n%d element(s)/reference(s) skipped - hover for details" % len(errs))
        widgets = [self.w[k] for k in ["ground_src", "x0", "y0", "rotation"]]
        for wd in widgets:
            wd.blockSignals(True)
        self.w["ground_src"].setCurrentText(GROUND_SOURCES[1])
        if vals["aoi_place"]:
            ang, _, _ = min_area_rect_axis(poly)
            a = math.radians(ang)
            half = 0.3 * max(vals["L"], 20.0)
            za = tin.z(cx + half * math.cos(a), cy + half * math.sin(a))
            zb = tin.z(cx - half * math.cos(a), cy - half * math.sin(a))
            if za > zb:
                ang += 180.0       # local +X (outlet / dam) points downhill
            ang = (ang + 180.0) % 360.0 - 180.0
            self.w["x0"].setValue(cx)
            self.w["y0"].setValue(cy)
            self.w["rotation"].setValue(ang)
        for wd in widgets:
            wd.blockSignals(False)
        x0, y0 = self.w["x0"].value(), self.w["y0"].value()
        zc = tin.z(x0, y0)
        dz = round(zc - self.w["z_eg"].value(), 2)
        if abs(dz) >= 0.05:
            msg = ("Existing ground at the basin centre is El. %.2f (TIN); the design elevations are set up for "
                   "El. %.2f.\n\nShift all design elevations (floor, bench, pool, WQ, design, Q100, riser, "
                   "barrel invert and any overrides) by %+.2f ft?" % (zc, self.w["z_eg"].value(), dz))
            if QMessageBox.question(self, APP_TITLE, msg) == QMessageBox.Yes:
                for k in ELEV_KEYS:
                    wd = self.w.get(k)
                    if wd is None or (k.endswith("_override") and wd.value() <= 0):
                        continue
                    wd.blockSignals(True)
                    wd.setValue(wd.value() + dz)
                    wd.blockSignals(False)
                self.w["z_eg"].blockSignals(True)
                self.w["z_eg"].setValue(zc)
                self.w["z_eg"].blockSignals(False)
        self.recompute()
        self._scol(self.status, "#3FB950")
        self.status.setText("Ground TIN loaded from %d contour elements; basin graded to the contours." % st["elements"])

    def recompute(self):
        vals = self.values()
        wet = vals["basin_type"].startswith("Wet")
        self.w["z_pool"].setEnabled(wet)
        for k in ("z_bench", "bench_w"):
            self.w[k].setEnabled(vals["bench"])
        for k in ("es_full_q100", "fb_es", "z_es_override", "es_w_override", "es_min_w", "m_es", "es_side", "es_offset", "es_lining"):
            self.w[k].setEnabled(vals["es"])
        self.w["fb_noes"].setEnabled(not vals["es"])
        anti = vals["seepage"].startswith("Anti")
        for k in ("n_collars", "collar_p", "collar_t"):
            self.w[k].setEnabled(anti)
        circ = vals["riser_shape"].startswith("Circ")
        for k in ("riser_li", "riser_wi", "riser_t"):
            self.w[k].setEnabled(not circ)
        self.w["riser_id"].setEnabled(circ)
        self.w["rack_mat"].setEnabled(circ and vals["trash_rack"])
        use_tin = vals["ground_src"].startswith("Contours") and self.tin is not None
        for k in ("z_eg", "gx", "gy"):
            self.w[k].setEnabled(not use_tin)
        try:
            d = BasinDesign(vals, self.tin)
        except Exception as ex:
            self.design = None
            self._invalid = stage_conflicts(vals, vals["z_bot"], vals["z_top_override"] if vals["z_top_override"] > 0 else float("inf"))
            self._restyle_inputs()
            self.status.setText("Geometry error: %s" % ex)
            self._scol(self.status, "#F85149")
            self.b_gen.setEnabled(False)
            self.b_tbl.setEnabled(False)
            self.tblprev.set_design(None)
            return
        self.design = d
        if vals != self._fixes_vals:
            self._fixes = {}
        self._invalid = stage_conflicts(vals, d.z_out, d.z_top)
        self._restyle_inputs()
        self.b_gen.setEnabled(HAVE_MSTN)
        self.b_tbl.setEnabled(HAVE_MSTN)
        self.tblprev.set_design(d)
        self.plan.set_design(d)
        self.sect.set_design(d)
        self.dimplan.set_design(d)
        self._fill_dims(d)
        self._fill_compliance(d)
        self._fill_tables(d)
        cnt = {s: sum(1 for c in d.checks if c[0] == s) for s in (PASS, WARN, FAIL)}
        for s, c in self.chips.items():
            c.setText("%d %s" % (cnt[s], s))
        self._scol(self.status, "#8B949E")
        self.status.setText("Top %.2f  \u00B7  Q100 %.2f  \u00B7  Aux. spillway %s  \u00B7  100-yr storage %.2f ac-ft  \u00B7  Cut %.0f CY / Fill %.0f CY" % (
            d.z_top, d.p["z_100"], ("%.2f x %.0f ft" % (d.z_sp, d.r["es_B"])) if d.z_sp is not None else "none",
            d.r["V_100"] / 43560.0, d.r["cut_cy"], d.r["fill_cy"]))

    def _fill_compliance(self, d):
        html = ["<div style='font-family:Segoe UI; font-size:10pt;'>"]
        order = {FAIL: 0, WARN: 1, PASS: 2, INFO: 3}
        flt = self._cfilter
        link = tc("#58A6FF")
        if flt:
            n = sum(1 for c in d.checks if c[0] == flt)
            html.append("<p style='margin:0 0 8px 0; color:%s;'>Showing <b>%d %s</b> check(s) only &nbsp;\u00B7&nbsp; "
                        "<a href='filter:all' style='color:%s;'>Show all %d</a></p>" % (tc("#C9D1D9"), n, flt, link, len(d.checks)))
        else:
            html.append("<p style='margin:0 0 8px 0; color:%s; font-size:8.5pt;'>Click a check to jump to its input.</p>" % tc("#6E7681"))
        nfail = sum(1 for c in d.checks if c[0] == FAIL)
        if nfail:
            html.append("<p style='margin:0 0 8px 0;'><a href='fixall' style='color:%s; font-weight:600;'>\u2728 Fix all %d FAIL check(s)\u2026</a>"
                        "<span style='color:%s; font-size:8.5pt;'> &nbsp;applies the first verified suggestion for each</span></p>"
                        % (link, nfail, tc("#6E7681")))
        for i, (s, title, detail, ref) in sorted(enumerate(d.checks), key=lambda ic: (order[ic[1][0]], ic[0])):
            if flt and s != flt:
                continue
            fg, bg = (tc(x) for x in STATUS_COLORS[s])
            key = check_key(title)
            head = ("<a href='chk:%d' style='color:%s; font-weight:600; text-decoration:none;'>%s \u203A</a>" % (i, tc("#F0F6FC"), title)
                    if key else "<span style='color:%s; font-weight:600;'>%s</span>" % (tc("#F0F6FC"), title))
            fix = ""
            adv = check_advice(title, s)
            if adv:
                fix = ("<br><span style='color:%s;'><b>How to fix:</b> %s</span>"
                       % (tc("#E3B341" if s == WARN else "#FF7B72"),
                          adv.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")))
            if s in (FAIL, WARN):
                fx = self._fixes.get(title)
                if fx is None:
                    fix += "<br><a href='fix:%d' style='color:%s;'>\U0001F527 Suggest fixes</a>" % (i, link)
                elif not fx:
                    fix += "<br><span style='color:%s;'>No automatic fix found - adjust the input manually.</span>" % tc("#8B949E")
                else:
                    rows = []
                    for j, (label, ch, st2) in enumerate(fx):
                        c2 = tc(STATUS_COLORS[st2][0])
                        rows.append("&nbsp;&nbsp;<a href='apply:%d:%d' style='color:%s; font-weight:600;'>Apply</a> &nbsp;%s "
                                    "<span style='color:%s; font-size:8.5pt;'>(\u2192 %s)</span>" % (i, j, link, label, c2, st2))
                    fix += ("<br><span style='color:%s; font-size:8.5pt;'>Suggested fixes (verified):</span><br>" % tc("#8B949E")
                            + "<br>".join(rows))
            html.append(
                "<table width='100%%' cellspacing='0' cellpadding='6' style='background:%s; margin-bottom:6px; border-left:3px solid %s;'>"
                "<tr><td width='58' valign='top'><span style='color:%s; font-weight:700;'>%s</span></td>"
                "<td>%s<br>"
                "<span style='color:%s;'>%s</span><br><span style='color:%s; font-size:8.5pt;'>%s</span>%s</td></tr></table>"
                % (tc("#161B22"), fg, fg, s, head, tc("#C9D1D9"), detail, tc("#6E7681"), ref, fix))
        html.append("<p style='color:" + tc("#6E7681") + "; font-size:8.5pt;'>Concept-level checks. Final design requires reservoir routing, "
                    "seepage / slope-stability analysis, structural design and approval by VDOT / DEQ.</p></div>")
        sb = self.compliance.verticalScrollBar()
        pos = sb.value()
        self.compliance.setHtml("".join(html))
        sb.setValue(pos)

    def show_compliance(self, status=None):
        self._cfilter = status
        if self.design is not None:
            self._fill_compliance(self.design)
            self.compliance.verticalScrollBar().setValue(0)
        self.right.setCurrentWidget(self.compliance)

    def _compliance_link(self, url):
        u = url.toString()
        if u == "filter:all":
            self.show_compliance(None)
        elif u == "fixall" and self.design is not None:
            self._fix_all()
        elif u.startswith("fix:") and self.design is not None:
            try:
                title = self.design.checks[int(u[4:])][1]
            except (ValueError, IndexError):
                return
            vals = self.values()
            self.status.setText("Testing fixes for \u201C%s\u201D\u2026" % title)
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                QApplication.processEvents()
                fx = suggest_fixes(vals, self.tin, title)
            finally:
                QApplication.restoreOverrideCursor()
            if vals != self._fixes_vals:
                self._fixes = {}
            self._fixes_vals = vals
            self._fixes[title] = fx
            self._fill_compliance(self.design)
            self.status.setText("%d verified fix(es) for \u201C%s\u201D - click Apply to use one." % (len(fx), title)
                                if fx else "No automatic fix found for \u201C%s\u201D." % title)
        elif u.startswith("apply:") and self.design is not None:
            try:
                i, j = (int(x) for x in u[6:].split(":"))
                title = self.design.checks[i][1]
                label, ch, st2 = self._fixes[title][j]
            except (ValueError, IndexError, KeyError):
                return
            self.apply_values(ch)
            self.status.setText("Applied fix: %s  (%s \u2192 %s)" % (label, title, st2))
            self._scol(self.status, "#3FB950")
        elif u.startswith("chk:") and self.design is not None:
            try:
                title = self.design.checks[int(u[4:])][1]
            except (ValueError, IndexError):
                return
            key = check_key(title)
            if key:
                self.focus_input(key)

    def _fix_all(self):
        vals = self.values()
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            self.status.setText("Testing fixes for all FAIL checks\u2026")
            QApplication.processEvents()
            new, done, left = auto_fix(vals, self.tin)
        finally:
            QApplication.restoreOverrideCursor()
        ch = {k: v for k, v in new.items() if vals.get(k) != v}
        if not ch:
            QMessageBox.information(self, APP_TITLE, "No automatic fixes were found for the FAIL checks.")
            return
        msg = "Apply these %d verified fix(es)?\n\n\u2022 %s" % (len(done), "\n\u2022 ".join(done))
        if left:
            msg += "\n\nStill failing afterwards (fix manually):\n\u2022 %s" % "\n\u2022 ".join(left)
        if QMessageBox.question(self, APP_TITLE, msg, QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes) != QMessageBox.Yes:
            return
        self.apply_values(ch)
        self.status.setText("Applied %d fix(es)%s." % (len(done), ("; %d FAIL check(s) remain" % len(left)) if left else " - no FAIL checks remain"))
        self._scol(self.status, "#3FB950" if not left else "#D29922")

    def focus_input(self, key):
        """Switch to the input tab holding the widget, scroll it into view, focus it and flash its border."""
        wd = self.w.get(key)
        if wd is None:
            return
        for i in range(self.tabs.count()):
            pg = self.tabs.widget(i)
            if pg.isAncestorOf(wd):
                self.tabs.setCurrentIndex(i)
                if isinstance(pg, QScrollArea):
                    QTimer.singleShot(0, lambda: pg.ensureWidgetVisible(wd, 40, 60))
                break
        wd.setFocus(Qt.OtherFocusReason)
        self._flash_key = key
        self._restyle_inputs()
        QTimer.singleShot(1800, self._end_flash)

    def _end_flash(self):
        self._flash_key = None
        self._restyle_inputs()

    def _restyle_inputs(self):
        """Combine the inline-validation (red) and jump-highlight (orange) borders on the input widgets."""
        bad = getattr(self, "_invalid", {})
        fk = getattr(self, "_flash_key", None)
        for k in set(bad) | set(getattr(self, "_styled", ())) | ({fk} if fk else set()):
            wd = self.w.get(k)
            if wd is None:
                continue
            if wd.property("tip0") is None:
                wd.setProperty("tip0", wd.toolTip())
            cls = type(wd).__name__
            if k == fk:
                css = "%s { border: 2px solid %s; border-radius: 4px; }" % (cls, tc("#E87722"))
            elif k in bad:
                css = "%s { border: 1px solid %s; }" % (cls, tc("#F85149"))
            else:
                css = ""
            wd.setStyleSheet(css)
            tip0 = wd.property("tip0") or ""
            wd.setToolTip(("\u26A0 " + bad[k] + ("\n\n" + tip0 if tip0 else "")) if k in bad else tip0)
        self._styled = set(bad) | ({fk} if fk else set())

    def _fill_tables(self, d):
        rows = d.summary_rows()
        self.summary.setRowCount(len(rows))
        for i, (a, b) in enumerate(rows):
            self.summary.setItem(i, 0, QTableWidgetItem(a))
            self.summary.setItem(i, 1, QTableWidgetItem(b))
        ss = d.r["stage_storage"]
        self.storage.setRowCount(len(ss))
        for i, (z, a, v) in enumerate(ss):
            for j, txt in enumerate(("%.2f" % z, "%.0f" % a, "%.0f" % v)):
                it = QTableWidgetItem(txt)
                it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.storage.setItem(i, j, it)

    DIM_RINGS = (("Bottom (floor)", "R0"), ("Top of emb. (inside)", "R_top_in"),
                 ("Crest (outside)", "crest_out"), ("Overall (outside toe)", "toe"))

    def _fill_dims(self, d):
        bb = PreviewWidget._bbox
        rows = []   # (label, (text, edit-key) for length col, (text, edit-key) for width col)
        for name, attr in self.DIM_RINGS:
            x0, y0, x1, y1 = bb(getattr(d, attr))
            rows.append((name, ("%.1f" % (x1 - x0), (attr, "L")), ("%.1f" % (y1 - y0), (attr, "W"))))
        rows.append(("Top width (crest berm)", ("", None), ("%.1f" % d.p["top_w"], ("top_w", None))))
        if d.has_bench:
            rows.append(("Bench width", ("", None), ("%.1f" % d.p["bench_w"], ("bench_w", None))))
            rows.append(("Bench elevation", ("", None), ("%.2f" % d.z_bench, ("z_bench", None))))
        rf = float(d.r.get("corner_r", 0.0) or 0.0)
        if rf > 0.05 or d.p["corner_r"] > 0:
            rows.append(("Corner R - floor", ("R %.1f" % rf, ("r_floor", None)), ("", None)))
            rows.append(("Corner R - top of emb.",
                         ("R %.1f" % (rf + d.p["m_in"] * (d.z_top - d.z_out)), ("r_top", None)), ("", None)))
        rows.append(("Depth (floor to top)", ("", None), ("%.2f" % (d.z_top - d.z_out), None)))
        ed_bg = QColor(tc("#1F6FEB"))
        ed_bg.setAlpha(40 if is_dark() else 28)
        ed_fg = QColor(tc(DIM_COLOR))
        self._dim_filling = True
        try:
            self.dimtab.setRowCount(len(rows))
            for i, (name, c1, c2) in enumerate(rows):
                it = QTableWidgetItem(name)
                it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                self.dimtab.setItem(i, 0, it)
                for j, (txt, key) in ((1, c1), (2, c2)):
                    it = QTableWidgetItem(txt)
                    it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    if key is None:
                        it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                    else:
                        it.setData(Qt.UserRole, key)
                        it.setBackground(QBrush(ed_bg))
                        it.setForeground(QBrush(ed_fg))
                        f = it.font()
                        f.setBold(True)
                        it.setFont(f)
                        it.setToolTip("Double-click to edit")
                    self.dimtab.setItem(i, j, it)
        finally:
            self._dim_filling = False

    def _dim_edited(self, it):
        if self._dim_filling or self.design is None:
            return
        key = it.data(Qt.UserRole)
        if not key:
            return
        try:
            t = float(re.sub(r"[^0-9.\-]", "", it.text()))
        except ValueError:
            self.recompute()
            return
        target, axis = key
        d = self.design
        if target in ("top_w", "bench_w", "z_bench"):
            self.w[target].setValue(t)
        elif target == "r_floor":
            self.w["corner_r"].setValue(max(0.0, t))
        elif target == "r_top":
            self.w["corner_r"].setValue(max(0.0, t - d.p["m_in"] * (d.z_top - d.z_out)))
        else:
            v = self._solve_dim(target, axis, t)
            if v is not None:
                self.w[axis].setValue(v)
        # refresh immediately so the table never shows the typed-but-unapplied value
        QTimer.singleShot(0, self.recompute)

    def _solve_dim(self, attr, axis, target):
        """Find L or W so the bounding-box length/width of ring `attr` equals target (secant iteration)."""
        sb = self.w[axis]
        lo, hi = sb.minimum(), sb.maximum()
        vals = self.values()
        idx = 0 if axis == "L" else 1

        def meas(v):
            vv = dict(vals)
            vv[axis] = v
            x0, y0, x1, y1 = PreviewWidget._bbox(getattr(BasinDesign(vv, self.tin), attr))
            return (x1 - x0, y1 - y0)[idx]

        try:
            v0 = vals[axis]
            m0 = meas(v0)
            v1 = min(hi, max(lo, v0 + (target - m0)))
            for _ in range(8):
                m1 = meas(v1)
                if abs(m1 - target) < 0.02:
                    break
                slope = (m1 - m0) / (v1 - v0) if abs(v1 - v0) > 1e-9 else 1.0
                if abs(slope) < 1e-6:
                    slope = 1.0
                v0, m0 = v1, m1
                v1 = min(hi, max(lo, v1 + (target - m1) / slope))
            return round(v1, sb.decimals())
        except Exception as ex:
            self.status.setText("Could not solve %s for %.1f ft: %s" % (axis, target, ex))
            self._scol(self.status, "#F85149")
            return None
    def generate(self):
        d = self.design
        if d is None or not HAVE_MSTN:
            return
        fails = [c for c in d.checks if c[0] == FAIL]
        if fails:
            msg = "The design has %d FAILED check(s):\n\n%s\n\nGenerate the 3D model anyway (concept only)?" % (
                len(fails), "\n".join(" \u2022 %s" % c[1] for c in fails))
            if QMessageBox.question(self, APP_TITLE, msg) != QMessageBox.Yes:
                return
        try:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            parts = d.build_parts()
            writer = MstnWriter(d.p["units"])
            gg = int(time.time()) % 2000000000
            self.last_basin_id = "SWM-%d" % gg
            if d.p["item_type"]:
                writer.item_data = d.item_data("SWM-%d" % gg)
                writer.water_data = d.water_items()
                if self.aoi_area:
                    writer.item_data["AOI_Area_sf"] = round(self.aoi_area, 1)
                    writer.item_data["AOI_Area_ac"] = round(self.aoi_area / 43560.0, 4)
            ids = writer.write(parts, d.p["x0"], d.p["y0"], d.p["rotation"], gg)
            n_ct = 0
            if d.p["contours"]:
                lines, labels = d.contour_annotation()
                cids = writer.write_contours(lines, labels, d.p["x0"], d.p["y0"], d.p["rotation"], gg, d.p["ct_text_h"])
                n_ct = len(cids)
                ids = ids + cids
            if d.p.get("ct_exist") and d.tin is not None:
                eids = writer.write_contours(d.existing_contours(), [], d.p["x0"], d.p["y0"], d.p["rotation"],
                                             gg, d.p["ct_text_h"], level_key="SWM-Contour-Existing")
                n_ct += len(eids)
                ids = ids + eids
            self.history.append((ids, "Basin", writer.model.GetModelId()))
            self._update_undo()
            n_off = 0
            if d.p["levels_off"]:
                try:
                    n_off = writer.set_levels_display(LEVELS_OFF, False)
                except Exception:
                    n_off = -1
                if n_off > 0:
                    self._sync_level_checks(False)
            nf = sum(len(pt.faces) for pt in parts)
            extra = []
            if n_ct:
                extra.append("%d contour lines/labels" % n_ct)
            if n_off > 0:
                extra.append("%d levels turned off" % n_off)
            elif n_off < 0:
                extra.append("could not turn levels off")
            if d.p["item_type"]:
                extra.append("item types on %d elements (contours, trench, water surfaces)" % writer.item_ok)
            self.status.setText("Created %d elements (%d faces) on HYD_SWM_* levels (ByLevel), graphic group %d%s." %
                                (len(ids), nf, gg, ("; " + "; ".join(extra)) if extra else ""))
            self._scol(self.status, "#3FB950" if writer.item_errors == 0 else "#D29922")
            self.status.setToolTip(("%d item type error(s). First: %s" % (writer.item_errors, writer.last_item_error))
                                   if writer.item_errors else "")
            if writer.item_errors:
                self.status.setText(self.status.text() + "  (%d item type errors - hover for details)" % writer.item_errors)
            try:
                MessageCenter.ShowInfoMessage("VDOT SWM basin created: %d elements" % len(ids), "", False)
                PyCadInputQueue.SendKeyin("FIT VIEW EXTENDED")
            except Exception:
                pass
        except Exception as ex:
            self.status.setText("Generation failed: %s" % ex)
            self._scol(self.status, "#F85149")
            try:
                MessageCenter.ShowErrorMessage("SWM basin generation failed", str(ex), False)
            except Exception:
                pass
        finally:
            QApplication.restoreOverrideCursor()

    def place_table(self):
        d = self.design
        if d is None or not HAVE_MSTN:
            return

        def on_pick(pt):
            QTimer.singleShot(0, lambda: self._write_table(d, pt))
        try:
            self._pt_tool = PointPickTool(on_pick, "Calc table: enter upper-left corner (reset to cancel)")
            self._pt_tool.InstallTool()
        except Exception as ex:
            self._scol(self.status, "#F85149")
            self.status.setText("Could not start the placement tool: %s" % ex)
            return
        self._scol(self.status, "#39C5CF")
        self.status.setText("Pick the upper-left corner of the calculation table in a view (reset to cancel)\u2026")

    def _write_table(self, d, pt):
        self._pt_tool = None
        if pt is None:
            self._scol(self.status, "#8B949E")
            self.status.setText("Calculation table placement cancelled.")
            return
        try:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            writer = MstnWriter(d.p["units"])
            k, go = writer.k, writer.go
            # A 3D view data point lands on the view's active depth, which can be anywhere (even the design-plane
            # limit), so ignore the picked Z and place the table at the basin's top-of-embankment elevation.
            X0, Y0 = (pt[0] - go.x) / k, (pt[1] - go.y) / k
            Z0 = float(getattr(d, "z_top", 0.0) or 0.0)
            prims, W, H = calc_table_layout(d, self.last_basin_id)
            h = max(float(d.p["tbl_text_h"]), 0.01)
            gg = (int(time.time()) + 1) % 2000000000
            ids = writer.write_table(prims, X0, Y0, Z0, h, gg)
            self.history.append((ids, "Table", writer.model.GetModelId()))
            self._update_undo()
            self._scol(self.status, "#3FB950")
            self.status.setText("Calculation table placed: %d elements, %.0f x %.0f ft on level %s (graphic group %d)." %
                                (len(ids), W * h, H * h, TBL_LEVEL, gg))
            try:
                MessageCenter.ShowInfoMessage("SWM calculation table placed (%d elements)" % len(ids), "", False)
                PyCadInputQueue.SendKeyin("UPDATE VIEW EXTENDED")
            except Exception:
                pass
        except Exception as ex:
            self._scol(self.status, "#F85149")
            self.status.setText("Table placement failed: %s" % ex)
        finally:
            QApplication.restoreOverrideCursor()

    def _hist_summary(self):
        """Human-readable list of everything placed this session, e.g. ['2 basins (222 elements)', ...]."""
        out = []
        for what, one, many in (("Basin", "basin", "basins"), ("Table", "calculation table", "calculation tables")):
            es = [e for e in self.history if e[1] == what]
            if es:
                out.append("%d %s (%d elements)" % (len(es), one if len(es) == 1 else many, sum(len(e[0]) for e in es)))
        sh = [e[0] for e in self.history if e[1] == "Sheet"]
        if sh:
            out.append("%d sheet model%s (%s)" % (len(sh), "" if len(sh) == 1 else "s", ", ".join("'%s'" % n for n in sh)))
        return out

    def delete_all(self):
        """Delete everything this session placed: the 3D basin(s), calculation table(s) and plan-sheet model(s)."""
        if not self.history or not HAVE_MSTN:
            self.status.setText("Nothing to delete.")
            return
        q = ("Delete everything placed this session?\n\n\u2022 " + "\n\u2022 ".join(self._hist_summary())
             + "\n\nAll inputs will then be reset to their defaults.")
        if QMessageBox.question(self, APP_TITLE, q) != QMessageBox.Yes:
            return
        entries, self.history = list(self.history), []
        self._update_undo()
        n = 0
        for e in entries:
            if e[1] != "Sheet":
                n += MstnWriter.delete(e[0], e[2] if len(e) > 2 else None)
        sheets = [e for e in entries if e[1] == "Sheet"]
        names = set(e[0] for e in sheets)
        back = next((e[3] for e in sheets if e[3] not in names), None)
        if back is None:
            try:
                back = str(ISessionMgr.GetActiveDgnFile().GetModelItemById(0).GetModelName())
            except Exception:
                back = "Default"
        self._delete_sheet_models(sheets, back, n)

    def _delete_sheet_models(self, sheets, back, n_elems, tries=0):
        """MicroStation cannot delete the active model, so switch to a non-sheet model first and
        retry once the switch has happened, then delete every sheet model."""
        f = ISessionMgr.GetActiveDgnFile()
        mids = set(e[2] for e in sheets)
        if sheets and ISessionMgr.GetActiveDgnModelRef().GetDgnModel().GetModelId() in mids:
            if tries == 0:
                PyCadInputQueue.SendKeyin('MODEL ACTIVE "%s"' % back)
            if tries < 100:
                QTimer.singleShot(30, lambda: self._delete_sheet_models(sheets, back, n_elems, tries + 1))
                return
            self.history.extend(sheets)
            self._update_undo()
            self._scol(self.status, "#F85149")
            self.status.setText("Deleted %d elements, but could not leave the sheet model - activate another model "
                                "and click Delete All again." % n_elems)
            return
        done, failed = 0, []
        for e in sheets:
            name, _, mid = e[0], e[1], e[2]
            if f.FindModelIdByName(name) != mid:
                continue                    # already deleted or renamed by the user
            rc = -1
            try:
                lr = f.LoadRootModelById(mid, True)
                rc = f.DeleteModel(lr[1] if isinstance(lr, tuple) else lr)
            except Exception as ex:
                rc = str(ex)
            if rc == 0:
                done += 1
            else:
                failed.append((e, rc))
        self._reset_after_delete()
        if failed:
            self.history.extend(e for e, _ in failed)
            self._update_undo()
            self._scol(self.status, "#F85149")
            self.status.setText("Deleted %d elements and %d sheet model(s); could not delete %s. Inputs reset to defaults." % (
                n_elems, done, ", ".join("'%s' (%s)" % (e[0], rc) for e, rc in failed)))
            return
        self._scol(self.status, "#8B949E")
        self.status.setText("Deleted everything: %d basin/table elements and %d sheet model(s). "
                            "Inputs reset to defaults." % (n_elems, done))

    def _reset_after_delete(self):
        """Put the dialog back to its start-up state: default inputs and no picked AOI / contour TIN."""
        self.tin = None
        self.aoi_area = None
        self.tin_info.setText("No contours loaded.")
        self.tin_info.setToolTip("")
        self._scol(self.tin_info, "#8B949E")
        self.apply_values(DEFAULTS)

    def _update_undo(self):
        b = getattr(self, "b_undo", None)
        if b is None:
            return
        if self.history:
            b.setText("Delete All (%d)" % len(self.history))
            b.setToolTip("Delete everything placed this session:\n\u2022 " + "\n\u2022 ".join(self._hist_summary()))
        else:
            b.setText("Delete All")
            b.setToolTip("Nothing placed yet in this session")
        b.setEnabled(bool(self.history) and HAVE_MSTN)

    def export_plan_sheet(self):
        import os
        d = self.design
        if d is None:
            return
        v = self.values()
        info = {k: str(v.get(k, "")).strip() for k in DEFAULTS if k.startswith("sh_")}
        want_pdf = not v["sh_output"].startswith("DGN")
        want_dgn = not v["sh_output"].startswith("PDF only")
        if want_dgn and not HAVE_MSTN:
            if not want_pdf:
                QMessageBox.information(self, APP_TITLE, "The DGN sheet model needs MicroStation - choose a PDF output.")
                return
            want_dgn = False
        fn = None
        if want_pdf:
            nm = "SWM_Basin_%s_Plan_Sheet.pdf" % (re.sub(r"[^\w\-]+", "_", info["sh_basin_no"] or "1"))
            fn, _ = QFileDialog.getSaveFileName(self, "Save plan sheet PDF", nm, "PDF (*.pdf)")
            if not fn:
                return
            if not fn.lower().endswith(".pdf"):
                fn += ".pdf"
        self.status.setText("Building plan sheet\u2026")
        QApplication.processEvents()
        QApplication.setOverrideCursor(Qt.WaitCursor)
        msgs = []
        try:
            sb, bd, meta = build_plan_sheet(d, info)
            out = None
            if want_pdf:
                ok, out = write_plan_sheet_pdf(bd.prims + sb.prims, fn, v["sh_size"])
                msgs.append(("PDF saved: %s" if ok else "no PDF printer (Edge / Chrome) - HTML saved: %s") % out)
            if want_dgn:
                back = ISessionMgr.GetActiveDgnModelRef().GetDgnModel().GetModelName()
                name, n, note = write_plan_sheet_dgn(sb, bd, meta, v, v["units"])
                mid = ISessionMgr.GetActiveDgnFile().FindModelIdByName(name)
                if mid >= 0:
                    self.history.append((name, "Sheet", mid, str(back)))
                    self._update_undo()
                msgs.append("sheet model '%s' (%d elements, 1\" = %d', %s)" % (name, n, meta["S"], note))
                try:
                    PyCadInputQueue.SendKeyin('MODEL ACTIVE "%s"' % name)
                    PyCadInputQueue.SendKeyin("FIT VIEW EXTENDED")
                except Exception:
                    pass
        except Exception as ex:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP_TITLE, "Plan sheet failed:\n%s" % ex)
            self.status.setText("Plan sheet failed: %s" % ex)
            return
        QApplication.restoreOverrideCursor()
        txt = "Plan sheet: " + "; ".join(msgs)
        if want_dgn:
            txt += "  - switch back to the 3D model before generating again."
        self.status.setText(txt)
        self.status.setToolTip(txt)
        if want_pdf and out:
            try:
                os.startfile(out)
            except Exception:
                pass

    def export_report(self):
        d = self.design
        if d is None:
            return
        fn, _ = QFileDialog.getSaveFileName(self, "Save PDF design report", "SWM_Basin_Report.pdf", "PDF (*.pdf)")
        if not fn:
            return
        if not fn.lower().endswith(".pdf"):
            fn += ".pdf"
        self.status.setText("Building PDF report\u2026")
        QApplication.processEvents()
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            ok, out = write_pdf_report(d, fn)
        except Exception as ex:
            ok, out = False, None
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP_TITLE, "PDF report failed:\n%s" % ex)
            self.status.setText("PDF report failed.")
            return
        QApplication.restoreOverrideCursor()
        if ok:
            self.status.setText("PDF report saved: %s" % out)
        else:
            self.status.setText("No PDF printer (Edge / Chrome) found - HTML report saved: %s" % out)
        try:
            import os
            os.startfile(out)
        except Exception:
            pass


# ==========================================================================
#  PDF report export (light-theme previews rendered at 3x + HTML -> PDF)
# ==========================================================================
REPORT_SS = 3.0                                             # supersampling for crisp print images
REPORT_VIEWS = (("dims", 1000, 700), ("section", 1000, 560))
REPORT_PLAN_GROW = 1.4                                      # max image growth for a north-up (rotated) plan


def report_plan_frame(d, wmax, hmax):
    """North-up report plan. The plan is drawn in local axes (local +X = rotation deg CCW from east), so the
    painter turns it rotation deg counter-clockwise. Returns (rot, widget w, h, image w, h): the widget is sized
    to the dimensioned drawing so the turned drawing fills a frame REPORT_PLAN_GROW x (wmax x hmax), never at a
    larger scale than the unrotated plan (labels keep their pixel size, so this keeps them as far apart)."""
    rot = float(d.p.get("rotation", 0.0) or 0.0) % 360.0
    if abs(rot) < 1e-9 or abs(rot - 360.0) < 1e-9:
        return 0.0, wmax, hmax, wmax, hmax
    xs, ys, _ = PreviewWidget.plan_extent(d)
    DX, DY = max(max(xs) - min(xs), 1e-6), max(max(ys) - min(ys), 1e-6)
    pl, pt, pr, pb = PLAN_DIM_PADS
    a = math.radians(rot)
    c, s = abs(math.cos(a)), abs(math.sin(a))
    W, H = wmax * REPORT_PLAN_GROW, hmax * REPORT_PLAN_GROW
    k = min((W - (pl + pr) * c - (pt + pb) * s) / (DX * c + DY * s),
            (H - (pl + pr) * s - (pt + pb) * c) / (DX * s + DY * c),
            (wmax - pl - pr) / DX, (hmax - pt - pb) / DY)
    k = max(k, 0.05)
    w, h = DX * k + pl + pr, DY * k + pt + pb
    return rot, int(math.ceil(w)), int(math.ceil(h)), int(math.ceil(w * c + h * s)), int(math.ceil(w * s + h * c))


def render_report_images(d, folder):
    """Plan (with dimensions), section and calc table as PNGs in folder. Returns the three file names."""
    import os
    from PyQt5.QtGui import QImage
    old = THEME["mode"]
    THEME["mode"] = "light"
    names = []
    try:
        jobs = [(PreviewWidget(m), w, h, "swm_%s.png" % m) for m, w, h in REPORT_VIEWS]
        tp = TablePreview()
        tp.set_design(d)
        if tp.data:
            _, tw, th = tp.data
            jobs.append((tp, 1000, int(round(24 + (1000 - 24) * th / tw)), "swm_table.png"))
        else:
            jobs.append((tp, 1000, 700, "swm_table.png"))
        for wdg, w, h, nm in jobs:
            rot, iw, ih = 0.0, w, h
            if isinstance(wdg, PreviewWidget):
                wdg.export = True
                wdg.set_design(d)
                if wdg.mode == "dims":
                    rot, w, h, iw, ih = report_plan_frame(d, w, h)
                    wdg.page_rot = -rot
            wdg.resize(w, h)
            img = QImage(int(iw * REPORT_SS), int(ih * REPORT_SS), QImage.Format_RGB32)
            img.setDotsPerMeterX(int(round(96 / 0.0254)))     # point fonts at screen size; qp.scale supersamples
            img.setDotsPerMeterY(int(round(96 / 0.0254)))
            img.fill(QColor(255, 255, 255))
            qp = QPainter(img)
            qp.scale(REPORT_SS, REPORT_SS)
            if rot:
                qp.translate(iw / 2.0, ih / 2.0)
                qp.rotate(-rot)
                qp.translate(-w / 2.0, -h / 2.0)
            wdg.paint_to(qp)
            qp.end()
            img.save(os.path.join(folder, nm), "PNG")
            names.append(nm)
            wdg.deleteLater()
    finally:
        THEME["mode"] = old
    return names


def write_pdf_report(d, pdf_path):
    """Returns (True, pdf_path) or (False, html_path) when no headless browser is available."""
    import os
    import shutil
    import tempfile
    work = tempfile.mkdtemp(prefix="swm_report_")      # private per-export folder (no lock collisions)
    try:
        imgs = render_report_images(d, work)
        html = report_html(d, imgs[0], imgs[1], imgs[2], datetime.datetime.now().strftime("%Y-%m-%d %H:%M"))
        hp = os.path.join(work, "SWM_Basin_Report.html")
        with open(hp, "w", encoding="utf-8") as fh:
            fh.write(html)
        if html_to_pdf(hp, os.path.abspath(pdf_path)):
            return True, os.path.abspath(pdf_path)
        # fallback: self-contained HTML beside the requested PDF
        import base64
        for nm in imgs:
            with open(os.path.join(work, nm), "rb") as fh:
                html = html.replace("src='%s'" % nm, "src='data:image/png;base64,%s'" % base64.b64encode(fh.read()).decode("ascii"))
        alt = os.path.splitext(os.path.abspath(pdf_path))[0] + ".html"
        with open(alt, "w", encoding="utf-8") as fh:
            fh.write(html)
        return False, alt
    finally:
        shutil.rmtree(work, ignore_errors=True)


# ==========================================================================
#  Plan sheet - VDOT "SWM BASIN #n DETAIL SHEET": plan, sections A-A / B-B,
#  basin data table, notes and scale bars on the VDOT 35" x 23" border.
#  Everything is built once as primitives in full-size sheet inches
#  (origin = lower-left of the plot shape) and written to SVG -> PDF and/or
#  to a DGN sheet model (border copied from the VDOT border DGN).
# ==========================================================================
SHEET_W, SHEET_H = 35.0, 23.0
SHEET_BORDER_FILE = "VDOT_Plan_Sheet_Border.dgn"
BORDER_ORIGIN_FT = (237732.0472, 6070.195)      # plot-shape lower-left in the border DGN (drawn at 1" = 100')
BORDER_FT_PER_IN = 100.0
PLAN_SCALES = [10, 20, 25, 30, 40, 50, 60, 100, 150, 200, 300, 400, 500]
SECT_SCALES = [5, 10, 20, 25, 30, 40, 50, 60, 100, 150, 200, 300, 400, 500]
VERT_SCALES = [1, 2, 5, 10, 20, 50]
SHEET_WATER = "WATER"                           # pseudo layer: blue in the PDF, HYD_SWM_SHEET_WSEL (blue) in the DGN
SHEET_SVG_COL = {LV_EXIST: "#7a7a7a", LV_SHEET_GRID: "#c4c4c4", SHEET_WATER: "#0000ff", LV_LIMIT: "#ff0000"}
SHEET_DASH = {1: "0.02 0.04", 2: "0.12 0.06", 3: "0.25 0.08", 4: "0.15 0.05 0.02 0.05"}
SHEET_NOTES = [
    "THE CONTRACTOR SHALL PROVIDE 'AS-BUILT' DRAWINGS OF ALL STORMWATER MANAGEMENT FACILITIES. THE 'AS-BUILT' DRAWINGS SHALL SHOW "
    "THE ACTUAL FINISHED GROUND CONTOURS, OUTLET STRUCTURE DIMENSIONS AND ELEVATIONS, ETC. AS THEY EXIST AT THE COMPLETION OF THE "
    "PROJECT. THESE DRAWINGS SHALL BE SIGNED AND SEALED BY THE LICENSED PROFESSIONAL ENGINEER OR LAND SURVEYOR REGISTERED IN THE "
    "STATE OF VIRGINIA. ALL COSTS SHALL BE INCLUDED UNDER CONSTRUCTION SURVEYING.",
    "RISER, BARREL, ANTI-SEEP COLLARS / SEEPAGE CONTROL AND CONCRETE CRADLE PER VDOT ROAD AND BRIDGE STANDARDS SWM-1 / SWM-DR. "
    "BARREL SHALL BE REINFORCED CONCRETE PIPE WITH RUBBER GASKET JOINTS.",
    "EMBANKMENT SIDE SLOPES 3:1 OR FLATTER UNLESS APPROVED BY THE GEOTECHNICAL ENGINEER. ELEVATIONS ARE FROM THE VDOT SWM BASIN "
    "GENERATOR (CONCEPT LEVEL); FINAL DESIGN REQUIRES ROUTING, SEEPAGE AND SLOPE STABILITY ANALYSES.",
]


def _nice_at_least(v, seq=(1, 2, 5, 10, 20, 25, 50, 100, 200, 250, 500, 1000)):
    for s in seq:
        if s >= v - 1e-9:
            return s
    return seq[-1]


def text_box(s, h):
    """Approximate (width, height) in inches of (multi-line) sheet text."""
    lines = str(s).split("\n")
    return max(len(t) for t in lines) * 0.9 * h, (len(lines) - 1) * 1.55 * h + h


def clip_polyline_rect(pts, x0, y0, x1, y1):
    """Clip a 2D polyline to a rectangle; returns the visible pieces."""
    out, cur = [], []
    for i in range(1, len(pts)):
        (ax, ay), (bx, by) = pts[i - 1][:2], pts[i][:2]
        dx, dy = bx - ax, by - ay
        t0, t1, ok = 0.0, 1.0, True
        for pp, qq in ((-dx, ax - x0), (dx, x1 - ax), (-dy, ay - y0), (dy, y1 - ay)):
            if abs(pp) < 1e-12:
                if qq < 0:
                    ok = False
                    break
            else:
                t = qq / pp
                if pp < 0:
                    t0 = max(t0, t)
                else:
                    t1 = min(t1, t)
        if not ok or t0 > t1:
            if len(cur) >= 2:
                out.append(cur)
            cur = []
            continue
        a = (ax + t0 * dx, ay + t0 * dy)
        b = (ax + t1 * dx, ay + t1 * dy)
        if cur and math.hypot(cur[-1][0] - a[0], cur[-1][1] - a[1]) < 1e-9:
            cur.append(b)
        else:
            if len(cur) >= 2:
                out.append(cur)
            cur = [a, b]
        if t1 < 1.0:
            out.append(cur)
            cur = []
    if len(cur) >= 2:
        out.append(cur)
    return out


class SheetBuilder(object):
    """Sheet primitives in full-size inches:
    ("pl", pts, weight, style, layer, closed, fill)  fill None / "k" black / "w" white / "g" grey
    ("tx", x, y, text, h, rot_deg, just, layer, font) just = LT..RB, font "i" italic / "n" normal / "b" bold
    ("el", cx, cy, rx, ry, weight, layer, fill)"""

    def __init__(self):
        self.prims = []
        self.boxes = []          # occupied text boxes for leader placement (x0, y0, x1, y1)

    def pl(self, pts, w=1, style=0, layer=LV_SHEET, closed=False, fill=None):
        pts = [(float(q[0]), float(q[1])) for q in pts]
        if len(pts) >= 2:
            self.prims.append(("pl", pts, w, style, layer, closed, fill))

    def line(self, x0, y0, x1, y1, w=1, style=0, layer=LV_SHEET):
        self.pl([(x0, y0), (x1, y1)], w, style, layer)

    def rect(self, x0, y0, x1, y1, w=1, style=0, layer=LV_SHEET, fill=None):
        self.pl([(x0, y0), (x1, y0), (x1, y1), (x0, y1)], w, style, layer, True, fill)

    def tx(self, x, y, s, h, rot=0.0, just="LB", layer=LV_SHEET, font="i", occupy=True):
        lines = str(s).split("\n")
        n, dy = len(lines), 1.55 * h
        v = just[1]
        if v == "T":
            offs = [-i * dy for i in range(n)]
        elif v == "B":
            offs = [(n - 1 - i) * dy for i in range(n)]
        else:
            offs = [((n - 1) / 2.0 - i) * dy for i in range(n)]
        a = math.radians(rot)
        nx, ny = -math.sin(a), math.cos(a)
        for ln, o in zip(lines, offs):
            if ln.strip():
                self.prims.append(("tx", x + nx * o, y + ny * o, ln, h, rot, just, layer, font))
        if occupy and abs(rot) < 1e-6:
            self.boxes.append(self.box_of(x, y, s, h, just))

    @staticmethod
    def box_of(x, y, s, h, just):
        w, hh = text_box(s, h)
        x0 = x if just[0] == "L" else (x - w if just[0] == "R" else x - w / 2)
        y0 = y - hh if just[1] == "T" else (y if just[1] == "B" else y - hh / 2)
        return (x0, y0, x0 + w, y0 + hh)

    def el(self, cx, cy, rx, ry, w=1, layer=LV_SHEET, fill=None):
        self.prims.append(("el", float(cx), float(cy), float(rx), float(ry), w, layer, fill))

    def arrow(self, tip, frm, size=0.09, layer=LV_SHEET):
        dx, dy = tip[0] - frm[0], tip[1] - frm[1]
        L = math.hypot(dx, dy)
        if L < 1e-9:
            return
        ux, uy = dx / L, dy / L
        bx, by = tip[0] - ux * size, tip[1] - uy * size
        hw = size * 0.3
        self.pl([tip, (bx - uy * hw, by + ux * hw), (bx + uy * hw, by - ux * hw)], 0, 0, layer, True, "k")

    def leader(self, target, tpos, text, h=0.08, just="LM", layer=LV_SHEET):
        self.tx(tpos[0], tpos[1], text, h, 0.0, just, layer)
        w, hh = text_box(text, h)
        if just[0] == "L":
            s = (tpos[0] - 0.05, tpos[1])
        elif just[0] == "R":
            s = (tpos[0] + 0.05, tpos[1])
        else:
            s = (tpos[0], tpos[1] - hh / 2 - 0.04) if target[1] < tpos[1] else (tpos[0], tpos[1] + hh / 2 + 0.04)
        if math.hypot(target[0] - s[0], target[1] - s[1]) > 0.12:
            self.pl([s, target], 1, 0, layer)
            self.arrow(target, s, 0.08, layer)

    def place_leader(self, target, text, region, h=0.08, layer=LV_SHEET, avoid=(), pts=(), step=0.1, maxd=4.0):
        """Put a leader label at the free spot (no overlap with placed text, avoid boxes or obstacle points)
        nearest the target inside region (x0, y0, x1, y1)."""
        w, hh = text_box(text, h)
        rx0, ry0, rx1, ry1 = region
        obst = list(self.boxes) + list(avoid)
        best = None
        tx_, ty_ = target
        pad = 0.04
        ny = int((ry1 - ry0) / step) + 1
        nx = int((rx1 - rx0) / step) + 1
        for j in range(ny):
            ay = ry0 + j * step
            if ay - hh / 2 < ry0 or ay + hh / 2 > ry1:
                continue
            for i in range(nx):
                ax = rx0 + i * step
                for just in ("LM", "RM"):
                    if just == "LM":
                        bx0, bx1 = ax, ax + w
                        if tx_ > ax + 0.1:
                            continue
                    else:
                        bx0, bx1 = ax - w, ax
                        if tx_ < ax - 0.1:
                            continue
                    if bx0 < rx0 or bx1 > rx1:
                        continue
                    dist = math.hypot(tx_ - ax, ty_ - ay)
                    if dist < 0.25 or dist > maxd or (best is not None and dist >= best[0]):
                        continue
                    by0, by1 = ay - hh / 2, ay + hh / 2
                    hit = False
                    for (ox0, oy0, ox1, oy1) in obst:
                        if bx0 - pad < ox1 and bx1 + pad > ox0 and by0 - pad < oy1 and by1 + pad > oy0:
                            hit = True
                            break
                    if not hit:
                        for (px, py) in pts:
                            if bx0 - pad < px < bx1 + pad and by0 - pad < py < by1 + pad:
                                hit = True
                                break
                    if not hit:
                        best = (dist, ax, ay, just)
        if best is None:
            if maxd < 40.0:
                return self.place_leader(target, text, region, h, layer, avoid, pts, step, 40.0)
            ax, ay, just = min(rx1 - w, max(rx0, tx_ + 0.3)), min(ry1 - hh / 2, ty_ + 0.4), "LM"
        else:
            _, ax, ay, just = best
        self.leader(target, (ax, ay), text, h, just, layer)

    def hatch(self, poly, angle=45.0, spacing=0.07, w=0, layer=LV_SHEET):
        """Parallel hatch lines clipped to a polygon (sheet inches)."""
        if len(poly) < 3:
            return
        a = math.radians(angle)
        c, s = math.cos(a), math.sin(a)
        rp = [(x * c + y * s, -x * s + y * c) for (x, y) in poly]     # rotate so the hatch is horizontal
        vs = [q[1] for q in rp]
        v = math.floor(min(vs) / spacing) * spacing + spacing / 2
        n = len(rp)
        while v < max(vs):
            xs = []
            for i in range(n):
                (x1, y1), (x2, y2) = rp[i], rp[(i + 1) % n]
                if (y1 > v) != (y2 > v):
                    xs.append(x1 + (v - y1) / (y2 - y1) * (x2 - x1))
            xs.sort()
            for k in range(0, len(xs) - 1, 2):
                u0, u1 = xs[k], xs[k + 1]
                if u1 - u0 > 1e-4:
                    self.line(u0 * c - v * s, u0 * s + v * c, u1 * c - v * s, u1 * s + v * c, w, 0, layer)
            v += spacing

    def dots(self, poly, spacing=0.08, r=0.018, layer=LV_SHEET, limit=500):
        """Riprap symbol: staggered small circles inside a polygon."""
        if len(poly) < 3:
            return
        xs, ys = [q[0] for q in poly], [q[1] for q in poly]
        n, j = 0, 0
        y = min(ys) + spacing / 2
        while y < max(ys) and n < limit:
            x = min(xs) + spacing / 2 + (spacing / 2 if j % 2 else 0.0)
            while x < max(xs) and n < limit:
                if point_in_poly(x, y, poly):
                    self.el(x, y, r, r, 0, layer)
                    n += 1
                x += spacing
            y += spacing * 0.87
            j += 1


def sheet_border_builtin(sb):
    """VDOT plan-sheet border / title block (transcribed from the VDOT border cell)."""
    sb.rect(1.98, 1.08, 33.98, 21.93, 7)
    for (y, xa, xb) in ((20.43, 28.08, 33.98), (21.53, 29.28, 33.98), (21.73, 28.08, 29.28), (21.73, 29.98, 33.28)):
        sb.line(xa, y, xb, y, 3)
    for x in (28.08, 29.28, 29.98, 33.28):
        sb.line(x, 20.43, x, 21.93, 3)
    sb.line(30.58, 20.43, 30.58, 21.73, 3)
    for (s, x, y) in (("REVISED", 28.69, 21.83), ("STATE", 29.64, 21.73), ("STATE", 31.64, 21.83), ("ROUTE", 30.28, 21.63),
                      ("PROJECT", 31.94, 21.63), ("SHEET NO.", 33.67, 21.73)):
        sb.tx(x, y, s, 0.085, 0, "CM", font="n", occupy=False)
    sb.tx(29.63, 20.98, "VA.", 0.16, 0, "CM", font="n", occupy=False)
    for i, s in enumerate(("DESIGN FEATURES RELATING TO CONSTRUCTION", "OR TO REGULATION AND CONTROL OF TRAFFIC",
                           "MAY BE SUBJECT TO CHANGE AS DEEMED", "NECESSARY BY THE DEPARTMENT")):
        sb.tx(28.19, (20.33, 20.15, 19.96, 19.77)[i], s, 0.095, 0, "LT", font="n", occupy=False)
    for (s, y, xd, yd) in (("PROJECT MANAGER", 21.79, 3.51, 21.73), ("SURVEYED BY, DATE", 21.60, 3.64, 21.55),
                           ("DESIGN BY", 21.41, 2.92, 21.35), ("SUBSURFACE UTILITY BY, DATE", 21.21, 4.46, 21.16)):
        sb.tx(2.08, y, s, 0.096, 0, "LM", font="n", occupy=False)
        sb.line(xd, yd, 7.34, yd, 1, 2)
    sb.line(28.48, 1.73, 33.98, 1.73, 1)
    for x in (28.48, 30.97, 32.98):
        sb.line(x, 1.08, x, 1.73, 1)
    sb.tx(31.96, 1.63, "PROJECT", 0.085, 0, "CM", font="n", occupy=False)
    sb.tx(33.52, 1.63, "SHEET NO.", 0.085, 0, "CM", font="n", occupy=False)
    for (xa, xb) in ((23.83, 25.95), (25.95, 28.08)):
        sb.rect(xa, 18.81, xb, 21.93, 2)
        sb.line(xa, 19.31, xb, 19.31, 2)
        sb.line(xa, 19.81, xb, 19.81, 2)
        for (s, y) in (("VDOT (Division) or Co. Name", 19.15), ("(Location), Virginia", 19.0), ("(TECHNICAL DISCIPLINE)", 18.85)):
            sb.tx((xa + xb) / 2, y, s, 0.08, 0, "CM", font="n", occupy=False)


def _grade_sampler(d):
    """z(x, y) of the finished-grade surface (max over overlapping faces) or None outside it."""
    tris = []
    for f in d.grade_faces():
        for k in range(1, len(f) - 1):
            a, b, c = f[0], f[k], f[k + 1]
            ar = (b[0] - a[0]) * (c[1] - a[1]) - (c[0] - a[0]) * (b[1] - a[1])
            if abs(ar) > 1e-9:
                tris.append((a, b, c, ar))
    cell = 10.0
    grid = {}
    for ti, (a, b, c, ar) in enumerate(tris):
        for i in range(int(math.floor(min(a[0], b[0], c[0]) / cell)), int(math.floor(max(a[0], b[0], c[0]) / cell)) + 1):
            for j in range(int(math.floor(min(a[1], b[1], c[1]) / cell)), int(math.floor(max(a[1], b[1], c[1]) / cell)) + 1):
                grid.setdefault((i, j), []).append(ti)

    def gz(x, y):
        best = None
        for ti in grid.get((int(math.floor(x / cell)), int(math.floor(y / cell))), ()):
            a, b, c, ar = tris[ti]
            w1 = ((b[0] - x) * (c[1] - y) - (c[0] - x) * (b[1] - y)) / ar
            w2 = ((c[0] - x) * (a[1] - y) - (a[0] - x) * (c[1] - y)) / ar
            w3 = 1.0 - w1 - w2
            if w1 >= -1e-7 and w2 >= -1e-7 and w3 >= -1e-7:
                z = w1 * a[2] + w2 * b[2] + w3 * c[2]
                best = z if best is None else max(best, z)
        return best
    return gz


def _eg_z(d, x, y):
    """Existing ground at local x, y; None outside the contour TIN."""
    if d.tin is not None and d.tin.find(*d.to_world(x, y)) < 0:
        return None
    return d.zg(x, y)


def _wet_span(prof, z, c0=0.0):
    """Walk outward from c0 along a sampled profile [(u, z)] until it rises above z."""
    pts = sorted(q for q in prof if q[1] is not None)
    if len(pts) < 2:
        return None, None
    i0 = min(range(len(pts)), key=lambda i: abs(pts[i][0] - c0))
    if pts[i0][1] >= z:
        return None, None
    lo = hi = None
    for i in range(i0, 0, -1):
        if pts[i - 1][1] >= z:
            (xa, za), (xb, zb) = pts[i - 1], pts[i]
            lo = xb if za == zb else xa + (z - za) / (zb - za) * (xb - xa)
            break
    for i in range(i0, len(pts) - 1):
        if pts[i + 1][1] >= z:
            (xa, za), (xb, zb) = pts[i], pts[i + 1]
            hi = xa if za == zb else xa + (z - za) / (zb - za) * (xb - xa)
            break
    return lo, hi


def _runs(samples):
    """Split [(u, z or None)] into continuous runs of defined values."""
    out, cur = [], []
    for u, z in samples:
        if z is None:
            if len(cur) >= 2:
                out.append(cur)
            cur = []
        else:
            cur.append((u, z))
    if len(cur) >= 2:
        out.append(cur)
    return out


def sheet_info_defaults(p):
    return {k: str(p.get(k, DEFAULTS.get(k, ""))).strip() for k in DEFAULTS if k.startswith("sh_")}


def build_plan_sheet(d, info=None):
    """Build the detail sheet. Returns (content SheetBuilder, built-in border SheetBuilder, meta)."""
    p, r = d.p, d.r
    info = info or sheet_info_defaults(p)
    n = info.get("sh_basin_no") or "1"
    sb = SheetBuilder()
    bd = SheetBuilder()
    sheet_border_builtin(bd)
    stages = [("100-YR", p["z_100"]), ("DESIGN (10-YR)", p["z_des"]), ("WQV", p["z_wq"])]
    riser_std = "SWM-DR" if d.circ else "SWM-1"
    lo, wo = r["riser_outer"]
    La = (r.get("apron_L") or max(1.8 * max(r["Qp"], 1.0) / d.D ** 1.5 + 7.0 * d.D, 10.0)) if p["apron"] else 0.0
    gz = _grade_sampler(d)

    # ---------------- title, header and title-block values
    sb.tx(15.6, 21.45, "SWM  BASIN  #%s  DETAIL  SHEET" % n, 0.3, 0, "CM", font="n")
    for key, xd, yd in (("sh_pm", 3.51, 21.73), ("sh_survey", 3.64, 21.55), ("sh_design", 2.92, 21.35), ("sh_sue", 4.46, 21.16)):
        if info.get(key):
            sb.tx(xd + 0.1, yd + 0.025, info[key], 0.09, 0, "LB", font="n")
    if info.get("sh_route"):
        sb.tx(30.28, 20.98, info["sh_route"], 0.14, 0, "CM", font="n")
    prj = info.get("sh_project", "")
    if prj:
        if len(prj) > 16 and ", " in prj:
            a, b = prj.split(", ", 1)
            prj2 = a + ",\n" + b
        else:
            prj2 = prj
        sb.tx(33.15, 20.98, prj2, 0.14, 0, "RM", font="n")
        sb.tx(31.97, 1.38, prj.split(", ")[0], 0.14, 0, "CM", font="n")
    if info.get("sh_sheet_no"):
        sb.tx(33.63, 20.98, info["sh_sheet_no"], 0.14, 0, "CM", font="n")
        sb.tx(33.48, 1.38, info["sh_sheet_no"], 0.14, 0, "CM", font="n")

    # ---------------- section scales first (the plan frame takes the space the sections leave)
    toe2 = [(q[0], q[1]) for q in d.toe]
    XB = -0.2 * p["L"]
    if d.es_geom:                                   # keep B-B out of the emergency spillway cut
        c, de, ne, B, mm = d.es_geom
        xs_es = [c[0] + de[0] * sl * B / 2 + ne[0] * sn * 30.0 for sl in (-1, 1) for sn in (-1, 1)]
        lo_es, hi_es = min(xs_es) - 8.0, max(xs_es) + 8.0
        for f_ in (-0.2, 0.0, -0.35, 0.15, -0.1, 0.25, -0.3):
            xb_ = f_ * p["L"]
            if not (lo_es <= xb_ <= hi_es) and abs(xb_ - d.riser_x) > 15.0:
                XB = xb_
                break
    xmin_t, xmax_t = min(q[0] for q in toe2), max(q[0] for q in toe2)
    ymin_t, ymax_t = min(q[1] for q in toe2), max(q[1] for q in toe2)
    sx0, sx1 = xmin_t - 10.0, max(xmax_t, d.x_end + La) + 10.0
    sy0, sy1 = ymin_t - 10.0, ymax_t + 10.0
    span = (sx1 - sx0) + (sy1 - sy0)
    H = SECT_SCALES[-1]
    for h_ in SECT_SCALES:
        if span / h_ <= 26.4:
            H = h_
            break
    dsA = max((sx1 - sx0) / 700.0, 0.25)
    dsB = max((sy1 - sy0) / 500.0, 0.25)
    nA = int((sx1 - sx0) / dsA) + 1
    nB = int((sy1 - sy0) / dsB) + 1
    gA = [(sx0 + i * dsA, gz(sx0 + i * dsA, 0.0)) for i in range(nA)]
    eA = [(sx0 + i * dsA, _eg_z(d, sx0 + i * dsA, 0.0)) for i in range(nA)]
    gB = [(sy0 + i * dsB, gz(XB, sy0 + i * dsB)) for i in range(nB)]
    eB = [(sy0 + i * dsB, _eg_z(d, XB, sy0 + i * dsB)) for i in range(nB)]
    zvals = [z for (_, z) in gA + eA + gB + eB if z is not None]
    z_low = min(zvals + [d.inv_out - (p["apron_t"] if La > 0 else 0.0) - d.tw - p["cradle_base"], p["inv_in"] - p["base_t"]])
    z_high = max(zvals + [d.z_top, p["z_riser"] + (d.rack["C"] / 12.0 + 0.5 if (d.rack and p["trash_rack"]) else 0.5)])
    zlo = math.floor((z_low - 2.0) / 5.0) * 5.0
    zhi = math.ceil((z_high + 2.0) / 5.0) * 5.0
    V = VERT_SCALES[-1]
    for v_ in VERT_SCALES:
        if (zhi - zlo) / v_ <= 4.6:
            V = v_
            break
    if V > H:
        H = V
    AX0 = 4.15
    AY0 = 3.1
    AW, AH = (sx1 - sx0) / H, (zhi - zlo) / V
    BX0 = AX0 + AW + 1.05
    BW = (sy1 - sy0) / H


    # ---------------- plan view: scale and window
    FX0, FY0, FX1, FY1 = 2.4, min(9.0, AY0 + AH + 1.55), 20.9, 20.8
    PW, PH = FX1 - FX0, FY1 - FY0
    # The plan is drawn north-up: local basin coordinates are turned by the flow-axis rotation
    # (same as to_world), so the sheet matches the design file orientation.
    rot = math.radians(p["rotation"])
    ca, sa = math.cos(rot), math.sin(rot)
    rot_deg = math.degrees(rot)

    def RT(x, y):
        return (x * ca - y * sa, x * sa + y * ca)

    def DV(v):
        return RT(v[0], v[1])

    def TA(ang):
        a_ = (ang + rot_deg) % 360.0
        if a_ > 180.0:
            a_ -= 360.0
        if a_ > 90.0:
            a_ -= 180.0
        elif a_ <= -90.0:
            a_ += 180.0
        return a_
    ext = [(q[0], q[1]) for q in d.toe] + [(d.x_end + La, 0.0)]
    if La > 0:
        ext += [(d.x_end + La, -(3.0 * d.D + La) / 2), (d.x_end + La, (3.0 * d.D + La) / 2)]
    sp_poly = None
    if d.es_geom:
        c, de, ne, B, mm = d.es_geom
        ww = p["top_w"] / 2.0 + 12.0
        sp_poly = [(c[0] + de[0] * sl * B / 2 + ne[0] * sn * ww, c[1] + de[1] * sl * B / 2 + ne[1] * sn * ww)
                   for (sl, sn) in ((-1, -1), (1, -1), (1, 1), (-1, 1))]
        ext += sp_poly
    lx0, lx1 = min(q[0] for q in ext), max(q[0] for q in ext)
    ly0, ly1 = min(q[1] for q in ext), max(q[1] for q in ext)
    ext_r = [RT(*q) for q in ext]
    bx0, bx1 = min(q[0] for q in ext_r), max(q[0] for q in ext_r)
    by0, by1 = min(q[1] for q in ext_r), max(q[1] for q in ext_r)
    S = PLAN_SCALES[-1]
    for s_ in PLAN_SCALES:
        if (bx1 - bx0) / s_ <= PW - 3.6 and (by1 - by0) / s_ <= PH - 2.8:
            S = s_
            break
    cx, cy = (bx0 + bx1) / 2.0, (by0 + by1) / 2.0
    pcx, pcy = (FX0 + FX1) / 2.0, (FY0 + FY1) / 2.0 + 0.1

    def M(x, y):
        u, v = RT(x, y)
        return (pcx + (u - cx) / S, pcy + (v - cy) / S)
    # plan window back in local coordinates (bounding box of its four corners)
    wcor = [(cx + (X - pcx) * S, cy + (Y - pcy) * S) for X in (FX0, FX1) for Y in (FY0, FY1)]
    wloc = [(u * ca + v * sa, -u * sa + v * ca) for (u, v) in wcor]
    wx0, wx1 = min(q[0] for q in wloc), max(q[0] for q in wloc)
    wy0, wy1 = min(q[1] for q in wloc), max(q[1] for q in wloc)

    def plan_pl(pts, w=1, style=0, layer=LV_SHEET, closed=False, fill=None):
        pts2 = [M(q[0], q[1]) for q in pts]
        if closed:
            pts2 = pts2 + [pts2[0]]
        for piece in clip_polyline_rect(pts2, FX0, FY0, FX1, FY1):
            sb.pl(piece, w, style, layer)
        if fill is not None and closed:
            sb.pl(pts2[:-1], 0, 0, layer, True, fill)

    sb.rect(FX0, FY0, FX1, FY1, 1)
    iv = max(float(p["ct_int"]), 0.01)
    maj_n = max(int(p["ct_major"]), 1)

    # existing contours over the plan window (masked inside the grading limits / outside the TIN)
    step = max(1.0, 0.12 * S)
    nx, ny = int(math.ceil((wx1 - wx0) / step)) + 1, int(math.ceil((wy1 - wy0) / step)) + 1
    gxs = [wx0 + i * step for i in range(nx + 1)]
    gys = [wy0 + j * step for j in range(ny + 1)]
    zz = {}

    def G(i, j):
        if (i, j) not in zz:
            z = _eg_z(d, gxs[i], gys[j])
            zz[(i, j)] = None if z is None else (gxs[i], gys[j], z)
        return zz[(i, j)]
    etris = []
    tbx = (min(q[0] for q in toe2), max(q[0] for q in toe2), min(q[1] for q in toe2), max(q[1] for q in toe2))
    for i in range(nx):
        for j in range(ny):
            mx_, my_ = gxs[i] + step / 2, gys[j] + step / 2
            if tbx[0] <= mx_ <= tbx[1] and tbx[2] <= my_ <= tbx[3] and point_in_poly(mx_, my_, toe2):
                continue
            a, b, c_, e = G(i, j), G(i + 1, j), G(i + 1, j + 1), G(i, j + 1)
            if a is None or b is None or c_ is None or e is None:
                continue
            etris.append((a, b, c_))
            etris.append((a, c_, e))
    eiv = iv
    if etris:
        zs_ = [q[2] for t in etris for q in t]
        rng = max(zs_) - min(zs_)
        for cand in sorted(set([iv] + [v for v in (1, 2, 5, 10, 20, 50, 100) if v >= iv])):
            if rng / cand <= 120:
                eiv = cand
                break
        ects = d._slice_tris(etris, eiv, eiv * maj_n)
        elines, elabels = d._contour_annotation(ects, "Major contours only", 0.07 * S, 6.0 * S)
        for (z, major, pl) in elines:
            plan_pl(pl, 2 if major else 1, 2, LV_EXIST)
        for (x, y, z, ang, t, major) in elabels:
            X, Y = M(x, y)
            if FX0 + 0.2 < X < FX1 - 0.2 and FY0 + 0.15 < Y < FY1 - 0.15:
                sb.tx(X, Y, t, 0.07, TA(ang), "CM", LV_EXIST, occupy=False)

    # proposed contours
    mode = p["ct_label"] if not p["ct_label"].startswith("No") else "Major contours only"
    plines, plabels = d._contour_annotation(d.proposed_contours(), mode, 0.075 * S, 5.0 * S)
    for (z, major, pl) in plines:
        plan_pl(pl, 2 if major else 1, 0, LV_PROP)
    for (x, y, z, ang, t, major) in plabels:
        X, Y = M(x, y)
        sb.tx(X, Y, t, 0.075, TA(ang), "CM", LV_PROP, occupy=False)

    # grading limits, embankment crest
    plan_pl(d.toe, 1, 3, LV_LIMIT, True)
    plan_pl(d.crest_out, 3, 0, LV_EMB, True)
    plan_pl(d.R_top_in, 3, 0, LV_EMB, True)

    # forebay berm
    fb = None
    if p["forebay"] and "fb_x" in r:
        xf = r["fb_x"]
        yy = []
        R0 = d.R0
        for i in range(len(R0)):
            (x1_, y1_), (x2_, y2_) = R0[i][:2], R0[(i + 1) % len(R0)][:2]
            if (x1_ > xf) != (x2_ > xf):
                yy.append(y1_ + (xf - x1_) / (x2_ - x1_) * (y2_ - y1_))
        if len(yy) >= 2:
            plan_pl([(xf, min(yy)), (xf, max(yy))], 5, 0, LV_EMB)
            fb = (xf, max(yy) * 0.5)

    # emergency spillway (hatched control section)
    if sp_poly:
        sp2 = [M(*q) for q in sp_poly]
        sb.pl(sp2, 2, 0, LV_SPILL, True)
        sb.hatch(sp2, 45.0, 0.07, 0, LV_SPILL)

    # riser, barrel, outlet apron
    if d.circ:
        X, Y = M(d.riser_x, 0.0)
        sb.el(X, Y, lo / 2 / S, lo / 2 / S, 2, LV_RISER, "g")
    else:
        plan_pl([(d.riser_x - lo / 2, -wo / 2), (d.riser_x + lo / 2, -wo / 2), (d.riser_x + lo / 2, wo / 2),
                 (d.riser_x - lo / 2, wo / 2)], 2, 0, LV_RISER, True, "g")
    xr1 = d.riser_x + lo / 2
    plan_pl([(xr1, -d.OD / 2), (d.x_end, -d.OD / 2), (d.x_end, d.OD / 2), (xr1, d.OD / 2)], 3, 0, LV_PIPE, True)
    ap_pts = []
    if La > 0:
        w1, w2 = 3.0 * d.D, 3.0 * d.D + La
        ap = [(d.x_end, -w1 / 2), (d.x_end + La, -w2 / 2), (d.x_end + La, w2 / 2), (d.x_end, w1 / 2)]
        ap2 = [M(*q) for q in ap]
        sb.pl(ap2, 1, 0, LV_SPILL, True)
        sb.dots(ap2, 0.07, 0.016, LV_SPILL)
        xs_, ys_ = [q[0] for q in ap2], [q[1] for q in ap2]
        nx_, ny_ = int((max(xs_) - min(xs_)) / 0.08) + 1, int((max(ys_) - min(ys_)) / 0.08) + 1
        ap_pts = [(min(xs_) + i * 0.08, min(ys_) + j * 0.08) for i in range(nx_) for j in range(ny_)
                  if point_in_poly(min(xs_) + i * 0.08, min(ys_) + j * 0.08, ap2)]

    sb.tx(*M(0.0, 0.0), s="BTM ELEV.\n=%.2f" % p["z_bot"], h=0.1, just="CM", layer=LV_TEXT)

    # north arrow (the plan is drawn north-up)
    nv = (0.0, 1.0)
    pv = (1.0, 0.0)
    ncx, ncy = 22.35, 19.55
    tip = (ncx + nv[0] * 0.75, ncy + nv[1] * 0.75)
    base = (ncx - nv[0] * 0.55, ncy - nv[1] * 0.55)
    notch = (ncx - nv[0] * 0.25, ncy - nv[1] * 0.25)
    sb.pl([tip, (base[0] + pv[0] * 0.24, base[1] + pv[1] * 0.24), notch], 1, 0, LV_SHEET, True, "k")
    sb.pl([tip, (base[0] - pv[0] * 0.24, base[1] - pv[1] * 0.24), notch], 1, 0, LV_SHEET, True)
    sb.tx(ncx + nv[0] * 1.0, ncy + nv[1] * 1.0, "N", 0.22, 0, "CM", font="b")

    # section cut lines
    tsx = [M(*q)[0] for q in toe2]
    tsy = [M(*q)[1] for q in toe2]
    txa, txb, tya, tyb = min(tsx), max(tsx), min(tsy), max(tsy)
    tb_box = (txa, tya, txb, tyb)
    ins = (FX0 + 0.35, FY0 + 0.35, FX1 - 0.35, FY1 - 0.35)

    def cut_line(p0, p1):
        pcs = clip_polyline_rect([M(*p0), M(*p1)], *ins)
        if pcs:
            return pcs[0][0], pcs[0][-1]
        return M(*p0), M(*p1)
    ea, eb = cut_line((lx0 - 15.0, 0.0), (lx1 + 15.0, 0.0))
    fa, fb_ = cut_line((XB, ly0 - 15.0), (XB, ly1 + 15.0))
    for (a0, a1, lab, dv) in ((ea, eb, "A", DV((0.0, 1.0))), (fa, fb_, "B", DV((-1.0, 0.0)))):
        sb.pl([a0, a1], 2, 4, LV_SHEET)
        for e in (a0, a1):
            t_ = (e[0] + dv[0] * 0.28, e[1] + dv[1] * 0.28)
            sb.line(e[0], e[1], t_[0], t_[1], 2)
            sb.arrow(t_, e, 0.1)
            sb.tx(e[0] + dv[0] * 0.43, e[1] + dv[1] * 0.43, lab, 0.16, 0, "CM", font="b")

    # plan title + scale bar
    sb.tx(pcx, FY0 - 0.28, "SWM BASIN #%s PLAN" % n, 0.16, 0, "CM", font="n")
    _scale_bar(sb, pcx - 1.0, FY0 - 0.78, S, "SCALE: 1\" = %d'" % S)

    # plan leaders
    pl_region = (FX0 + 0.08, FY0 + 0.08, FX1 - 0.08, FY1 - 0.08)
    avoid = [tb_box, (ncx - 1.2, ncy - 1.2, ncx + 1.2, ncy + 1.2)]
    leads = []
    leads.append((M(d.riser_x, wo / 2), "ST'D %s RISER\nTOP ELEV.=%.2f" % (riser_std, p["z_riser"])))
    xm = (xr1 + d.x_end) / 2
    leads.append((M(xm, d.OD / 2), "%.0f LF-%d\" RCP W/ RUBBER GASKETS\n& CONCRETE CRADLE" % (r["barrel_L"], p["barrel_d_in"])))
    cpt = d.emid(d.crest_cl, 1)
    leads.append((M(cpt[0], cpt[1] - 0.3 * p["W"]), "TOP OF DAM ELEV.=%.2f\n(%d' WIDE)" % (d.z_top, p["top_w"])))
    if La > 0:
        leads.append((M(d.x_end + La / 2, -1.0), "OUTLET PROTECTION\nCLASS I RIPRAP, La=%.0f'" % La))
    if fb:
        leads.append((M(*fb), "SEDIMENT FOREBAY BERM\nVOL.=%.0f CF" % r["fb_V"]))
    if sp_poly and d.es_geom:
        c, de, ne, B, mm = d.es_geom
        leads.append((M(c[0], c[1]), "EMERGENCY SPILLWAY\nCREST ELEV.=%.2f\nB=%d' BOTTOM WIDTH, %d:1 SIDES" % (d.z_sp, B, mm)))
    leads.append((M(*d.toe[d.ea(3)][:2]), "GRADING LIMITS"))
    cut_pts = [(a0[0] + (a1[0] - a0[0]) * t / 60.0, a0[1] + (a1[1] - a0[1]) * t / 60.0)
               for (a0, a1) in ((ea, eb), (fa, fb_)) for t in range(61)]
    cut_pts += ap_pts
    for (tg, s) in leads:
        sb.place_leader(tg, s, pl_region, 0.085, LV_TEXT, avoid, cut_pts)

    # structure callout ovals
    ovals = [(M(d.riser_x, -wo / 2), riser_std, DV((0.0, -1.0)))]
    if d.es_geom:
        c, de, ne, B, mm = d.es_geom
        ovals.append((M(c[0], c[1]), "ES-1", DV((ne[0], ne[1]))))
    for (P0, lab, dv) in ovals:
        ox, oy = P0[0] + dv[0] * 0.55, P0[1] + dv[1] * 0.55
        bxx = (ox - 0.4, oy - 0.15, ox + 0.4, oy + 0.15)
        if any(bxx[0] < b[2] and bxx[2] > b[0] and bxx[1] < b[3] and bxx[3] > b[1] for b in sb.boxes):
            ox, oy = ox + 0.0, oy - 0.4 * (1 if dv[1] <= 0 else -1)
        sb.el(ox, oy, 0.36, 0.13, 1, LV_TEXT)
        sb.tx(ox, oy, lab, 0.09, 0, "CM", LV_TEXT, font="n")

    # ---------------- sections A-A (along the barrel) and B-B (across the basin at x = XB)
    def A(x, z):
        return (AX0 + (x - sx0) / H, AY0 + (z - zlo) / V)

    def Bm(u, z):
        return (BX0 + (u - sy0) / H, AY0 + (z - zlo) / V)

    for (X0_, W_, u0, u1, title, gl, el_, Fm) in ((AX0, AW, sx0, sx1, "A-A", gA, eA, A), (BX0, BW, sy0, sy1, "B-B", gB, eB, Bm)):
        _section_grid(sb, X0_, AY0, W_, AH, u0, u1, zlo, zhi, H, V)
        sb.tx(X0_ + W_ / 2, AY0 + AH + 0.34, "SWM BASIN #%s SECTION %s" % (n, title), 0.14, 0, "CB", font="n")
        sb.tx(X0_ + W_ / 2, AY0 + AH + 0.12, "HORIZ. 1\" = %d'   VERT. 1\" = %d'" % (H, V), 0.08, 0, "CB", font="n")
        for run in _runs(el_):
            sb.pl([Fm(u, z) for (u, z) in run], 1, 2, LV_EXIST)
        for run in _runs(gl):
            sb.pl([Fm(u, z) for (u, z) in run], 4, 0, LV_PROP)

    # topsoil hatch on the basin floor (12")
    R0xy = [(q[0], q[1]) for q in d.R0]
    for (gl, Fm, f_xy) in ((gA, A, lambda u: (u, 0.0)), (gB, Bm, lambda u: (XB, u))):
        fl = [(u, z) for (u, z) in gl if z is not None and point_in_poly(f_xy(u)[0], f_xy(u)[1], R0xy)]
        for run in _runs_contig(fl, max(dsA, dsB) * 1.5):
            poly = [Fm(u, z) for (u, z) in run] + [Fm(u, z - 1.0) for (u, z) in reversed(run)]
            sb.hatch(poly, 45.0, 0.05, 0, LV_PROP)

    # water surfaces
    ptsA = [A(u, z) for (u, z) in gA + eA if z is not None]
    ptsB = [Bm(u, z) for (u, z) in gB + eB if z is not None]
    for i, (nm, z) in enumerate(stages):
        a, b = _wet_span(gA, z, 0.0)
        if a is not None and b is not None:
            b = min(b, d.riser_x - lo / 2)
            P0, P1 = A(a, z), A(b, z)
            ptsA += [(P0[0] + (P1[0] - P0[0]) * t / 40.0, P0[1]) for t in range(41)]
            sb.pl([P0, P1], 1, 0, SHEET_WATER)
            _wl_symbol(sb, P0[0] + 0.25, z, A)
            sb.leader((P0[0] + 0.25, P0[1]), (AX0 - 0.55, AY0 + AH - 0.2 - i * 0.32), "%s=%.2f" % (nm, z), 0.075, "RM", SHEET_WATER)
        a, b = _wet_span(gB, z, 0.0)
        if a is not None and b is not None:
            P0, P1 = Bm(a, z), Bm(b, z)
            ptsB += [(P0[0] + (P1[0] - P0[0]) * t / 40.0, P0[1]) for t in range(41)]
            sb.pl([P0, P1], 1, 0, SHEET_WATER)
            _wl_symbol(sb, P1[0] - 0.25, z, Bm)
            sb.leader((P1[0] - 0.25, P1[1]), (BX0 + BW + 0.2, AY0 + AH - 0.2 - i * 0.32), "%s=%.2f" % (nm, z), 0.075, "LM", SHEET_WATER)

    # riser + base (+ trash rack) in A-A
    zb = p["inv_in"]
    xl, xr_ = d.riser_x - lo / 2, d.riser_x + lo / 2
    rz1 = p["z_riser"]
    sb.pl([A(xl, zb), A(xr_, zb), A(xr_, rz1), A(xl, rz1)], 2, 0, LV_RISER, True, "w")
    t_ = d.riser_t
    sb.pl([A(xl + t_, zb), A(xl + t_, rz1)], 1, 2, LV_RISER)
    sb.pl([A(xr_ - t_, zb), A(xr_ - t_, rz1)], 1, 2, LV_RISER)
    bpj = p["base_proj"]
    base = [A(xl - bpj, zb - p["base_t"]), A(xr_ + bpj, zb - p["base_t"]), A(xr_ + bpj, zb), A(xl - bpj, zb)]
    sb.pl(base, 2, 0, LV_RISER, True)
    sb.hatch(base, 45.0, 0.04, 0, LV_RISER)
    sb.hatch(base, -45.0, 0.04, 0, LV_RISER)
    rack_lab = ""
    if p["trash_rack"]:
        if d.rack:
            A_ft, C_ft = d.rack["A"] / 12.0, d.rack["C"] / 12.0
            rx0, rx1 = d.riser_x - A_ft / 2, d.riser_x + A_ft / 2
            sb.pl([A(rx0, rz1), A(rx0, rz1 + C_ft), A(rx1, rz1 + C_ft), A(rx1, rz1)], 2, 0, LV_RISER)
            k_ = 1
            while k_ < 6:
                xx = rx0 + k_ * A_ft / 6
                sb.pl([A(xx, rz1), A(xx, rz1 + C_ft)], 1, 0, LV_RISER)
                k_ += 1
            rack_lab = "\nW/ %d\" %s TRASH RACK" % (d.rack["id"], "HDPE" if d.rack["mat"].startswith("HDPE") else "GALV. STEEL")
        else:
            sb.pl([A(xl - 1.0, r["orifice_inv"]), A(xl - 1.0, rz1), A(xl, rz1)], 1, 0, LV_RISER)
    d_o = p["wq_orifice_in"] / 12.0
    Po = A(xl, r["orifice_inv"] + d_o / 2)
    sb.el(Po[0], Po[1], max(d_o / 2 / H, 0.02), max(d_o / 2 / V, 0.02), 1, LV_RISER, "k")

    # barrel, cradle, seepage control, outlet riprap in A-A
    ia, ib = p["inv_in"], d.inv_out
    s_ = (ia - ib) / max(d.x_end - d.x_start, 1e-6)

    def zi(x):
        return ia - (x - d.x_start) * s_
    pipe = [A(xr_, zi(xr_) - d.tw), A(d.x_end, ib - d.tw), A(d.x_end, ib + d.D + d.tw), A(xr_, zi(xr_) + d.D + d.tw)]
    sb.pl(pipe, 2, 0, LV_PIPE, True, "w")
    for off in (0.0, d.D):
        sb.pl([A(xr_, zi(xr_) + off), A(d.x_end, ib + off)], 1, 2, LV_PIPE)
    if p["cradle"]:
        cb = p["cradle_base"]
        cr = [A(xr_, zi(xr_) - d.tw - cb), A(d.x_end, ib - d.tw - cb), A(d.x_end, ib - d.tw), A(xr_, zi(xr_) - d.tw)]
        sb.pl(cr, 1, 0, LV_PIPE, True)
        sb.hatch(cr, 45.0, 0.05, 0, LV_PIPE)
    n_c = r.get("n_collars", 0)
    seep_lab = None
    rk_top = rz1 + (d.rack["C"] / 12.0 if (p["trash_rack"] and d.rack) else 0.0)
    boxA = [A(xl - bpj - (1.0 if (p["trash_rack"] and not d.rack) else 0.0), zb - p["base_t"]) + A(xr_ + bpj, rk_top)]
    cbz = d.tw + (p["cradle_base"] if p["cradle"] else 0.0)
    for k_ in range(8):
        xa_ = xr_ + (d.x_end - xr_) * k_ / 8.0
        xb_ = xr_ + (d.x_end - xr_) * (k_ + 1) / 8.0
        boxA.append(A(xa_, zi(xb_) - cbz) + A(xb_, zi(xa_) + d.D + d.tw))
    if p["seepage"].startswith("Anti") and n_c:
        Lp = math.hypot(d.x_end - d.x_start, ia - ib)
        first = (xr_ - d.x_start) + 2.0
        spn = max(min(r.get("Ls", Lp * 0.6), Lp - 4.0) - first, 0.0)
        sp = spn / max(n_c - 1, 1)
        xc0 = None
        for k in range(n_c):
            dist = first + (k * sp if n_c > 1 else spn / 2.0)
            dist = min(dist, Lp - p["collar_t"] - 1.0)
            xc = d.x_start + dist * (d.x_end - d.x_start) / Lp
            xc0 = xc if xc0 is None else xc0
            zc = zi(xc) + d.D / 2
            hh = d.OD / 2 + p["collar_p"]
            boxA.append(A(xc, zc - hh) + A(xc + p["collar_t"], zc + hh))
            sb.pl([A(xc, zc - hh), A(xc + p["collar_t"], zc - hh), A(xc + p["collar_t"], zc + hh), A(xc, zc + hh)],
                  1, 0, LV_PIPE, True, "k")
        seep_lab = (A(xc0, zi(xc0) + d.D / 2 + d.OD / 2 + p["collar_p"]),
                    "ANTI-SEEP COLLARS (%d), %.1f' PROJ." % (n_c, p["collar_p"]))
    elif not p["seepage"].startswith("Anti"):
        xc = d.emid(d.crest_cl, 1)[0] + p["top_w"] / 2.0
        zc = zi(xc) + d.D / 2
        zt = min(zc + d.OD / 2 + 3.0 * d.OD, d.z_top - 2.0)
        fd = [A(xc - 1.5, zc - d.OD / 2 - 2.0), A(xc + 1.5, zc - d.OD / 2 - 2.0), A(xc + 1.5, zt), A(xc - 1.5, zt)]
        sb.pl(fd, 1, 0, LV_PIPE, True)
        sb.dots(fd, 0.05, 0.012, LV_PIPE)
        seep_lab = (A(xc, zt), "FILTER DIAPHRAGM")
    if La > 0:
        rp_ = [A(d.x_end, ib - p["apron_t"]), A(d.x_end + La, ib - p["apron_t"]), A(d.x_end + La, ib), A(d.x_end, ib)]
        sb.pl(rp_, 1, 0, LV_SPILL, True)
        sb.dots(rp_, 0.05, 0.012, LV_SPILL)
        boxA.append(A(d.x_end, ib - p["apron_t"]) + A(d.x_end + La, ib))

    # slope labels
    def slope_label(Fm, gl, ua, ub, m, side):
        za, zb_ = gz_at(gl, ua), gz_at(gl, ub)
        if za is None or zb_ is None or abs(ub - ua) < 1e-6:
            return
        Pa, Pb = Fm(ua, za), Fm(ub, zb_)
        ang = math.degrees(math.atan2(Pb[1] - Pa[1], Pb[0] - Pa[0]))
        if ang > 90:
            ang -= 180
        elif ang < -90:
            ang += 180
        mx_, my_ = (Pa[0] + Pb[0]) / 2, (Pa[1] + Pb[1]) / 2
        a_ = math.radians(ang)
        sb.tx(mx_ - math.sin(a_) * 0.07, my_ + math.cos(a_) * 0.07, "%g:1" % m, 0.075, ang, "CB", LV_TEXT, occupy=False)
    slope_label(A, gA, d.emid(d.crest_out, 1)[0] + 1.0, d.emid(d.toe, 1)[0] - 1.0, p["m_ex"], 1)
    slope_label(A, gA, d.emid(d.R_top_in, 3)[0] + 1.0, d.emid(d.R0, 3)[0] - 1.0, p["m_in"], -1)
    by_top = [q for q in (gB) if q[1] is not None]
    if by_top:
        ys_in = [u for (u, z) in gB if z is not None and abs(z - d.z_top) < 0.05]
        if ys_in:
            u_in = max(u for u in ys_in if u < 0) if any(u < 0 for u in ys_in) else None
            fl_u = [u for (u, z) in gB if z is not None and point_in_poly(XB, u, R0xy)]
            if u_in is not None and fl_u:
                slope_label(Bm, gB, u_in + 1.0, min(fl_u) - 1.0, p["m_in"], -1)

    # section leaders
    regA = (AX0 + 0.05, AY0 + 0.05, AX0 + AW - 0.05, AY0 + AH - 0.05)
    regB = (BX0 + 0.05, AY0 + 0.05, BX0 + BW - 0.05, AY0 + AH - 0.05)
    obA = [b for b in [(Pp[0], Pp[1]) for Pp in ptsA]]
    obA += [A(xl - bpj + k_ * 0.5, zb) for k_ in range(int((lo + 2 * bpj) / 0.5) + 1)]
    obA += [A(xl, rz1), A(xr_, rz1), A(xl, (zb + rz1) / 2), A(xr_, (zb + rz1) / 2)]
    obA += [A(d.x_start + k_ * 2.0, zi(d.x_start + k_ * 2.0) + d.D / 2) for k_ in range(int((d.x_end - d.x_start) / 2.0) + 1)]
    lA = []
    lA.append((A(d.riser_x, rz1), "ST'D %s RISER%s\nTOP ELEV.=%.2f" % (riser_std, rack_lab, rz1)))
    lA.append((Po, "WQ ORIFICE (%.2f\" DIA.)\nINV.=%.2f" % (p["wq_orifice_in"], r["orifice_inv"])))
    xm = (xr_ + d.x_end) / 2
    lA.append((A(xm, zi(xm) - d.tw - (p["cradle_base"] if p["cradle"] else 0.0) / 2),
               "%.0f LF-%d\" RCP WITH RUBBER GASKETS%s\nINV.(IN)=%.2f  INV.(OUT)=%.2f"
               % (r["barrel_L"], p["barrel_d_in"], " AND CONCRETE CRADLE" if p["cradle"] else "", ia, ib)))
    if seep_lab:
        lA.append(seep_lab)
    if La > 0:
        lA.append((A(d.x_end + La / 2, ib - p["apron_t"] / 2), "OUTLET PROTECTION\nCLASS I RIPRAP"))
    crest_x = d.emid(d.crest_cl, 1)[0]
    lA.append((A(crest_x, d.z_top), "TOP OF DAM\nELEV.=%.2f\n(%d' WIDE)" % (d.z_top, p["top_w"])))
    lA.append((A(-p["L"] / 4, gz_at(gA, -p["L"] / 4) or p["z_bot"]), "BOTTOM ELEV.=%.2f\n12\" TOPSOIL" % p["z_bot"]))
    e_ok = [(u, z) for (u, z) in eA if z is not None]
    if e_ok:
        u_, z_ = e_ok[min(len(e_ok) - 1, max(0, len(e_ok) // 12))]
        lA.append((A(u_, z_), "EX. GROUND"))
    gx_ = xmin_t + 0.35 * (d.emid(d.crest_out, 3)[0] - xmin_t)
    if gz_at(gA, gx_) is not None:
        lA.append((A(gx_, gz_at(gA, gx_)), "PROP. GRADE"))
    for (tg, s) in lA:
        sb.place_leader(tg, s, regA, 0.075, LV_TEXT, boxA, obA, 0.08)
    lB = [(Bm(0.0, p["z_bot"] if gz_at(gB, 0.0) is None else gz_at(gB, 0.0)), "BOTTOM ELEV.=%.2f" % p["z_bot"])]
    e_ok = [(u, z) for (u, z) in eB if z is not None]
    if e_ok:
        u_, z_ = e_ok[min(len(e_ok) - 1, max(0, len(e_ok) // 12))]
        lB.append((Bm(u_, z_), "EX. GROUND"))
    for (tg, s) in lB:
        sb.place_leader(tg, s, regB, 0.075, LV_TEXT, (), ptsB, 0.08)

    # ---------------- basin data table
    TX0, TX1, TY = 24.2, 33.6, 18.35
    rows = [("BASIN TYPE", p["basin_type"].upper()),
            ("100-YR INFLOW (Q100)", "%.1f CFS" % p["q100"]),
            ("BOTTOM ELEV.", "%.2f" % p["z_bot"]),
            ("WQV WSEL / STORAGE", "%.2f / %s CF" % (p["z_wq"], "{:,.0f}".format(r["V_wq"]))),
            ("DESIGN (10-YR) WSEL / STORAGE", "%.2f / %s CF" % (p["z_des"], "{:,.0f}".format(r["V_des"]))),
            ("100-YR WSEL / STORAGE", "%.2f / %s CF" % (p["z_100"], "{:,.0f}".format(r["V_100"])))]
    if d.z_sp is not None:
        rows.append(("EMERGENCY SPILLWAY CREST", "%.2f (B=%d', %d:1 SIDES)" % (d.z_sp, r.get("es_B", 0), p["m_es"])))
    rows += [("TOP OF DAM / FREEBOARD", "%.2f / %.2f' (REQ. %.1f')" % (d.z_top, d.z_top - p["z_100"], r["fb_req"])),
             ("TOP WIDTH / SIDE SLOPES", "%d' / %g:1 IN, %g:1 OUT" % (p["top_w"], p["m_in"], p["m_ex"])),
             ("RISER (ST'D %s)" % riser_std, ("%d\" I.D. CIRCULAR, CREST %.2f" % (d.rack["id"], p["z_riser"])) if d.circ
              else ("%.1f' x %.1f', CREST %.2f" % (d.riser_li, d.riser_wi, p["z_riser"])))]
    if d.circ and p["trash_rack"] and d.rack:
        rows.append(("TRASH RACK (SWM-DR)", "%s, A=%g\" C=%g\"%s" % ("HDPE" if d.rack["mat"].startswith("HDPE") else "GALV. STEEL",
                                                                   d.rack["A"], d.rack["C"], ", ACCESS DOOR" if d.rack.get("door") else "")))
    rows += [("WQ ORIFICE", "%.2f\" DIA., INV. %.2f" % (p["wq_orifice_in"], r["orifice_inv"])),
             ("BARREL", "%.0f LF %d\" RCP @ %.2f%%" % (r["barrel_L"], p["barrel_d_in"], p["barrel_s"])),
             ("SEEPAGE CONTROL", ("%d ANTI-SEEP COLLARS" % n_c) if p["seepage"].startswith("Anti") else "FILTER DIAPHRAGM"),
             ("PRINCIPAL / AUX. CAPACITY", "%.1f / %.1f CFS" % (r["Qp"], r.get("Qes", 0.0))),
             ("WQV DRAWDOWN", "%.1f HR" % r["drawdown_hr"]),
             ("EARTHWORK CUT / FILL", "%s / %s CY" % ("{:,.0f}".format(r["cut_cy"]), "{:,.0f}".format(r["fill_cy"])))]
    rh = 0.3
    split_x = TX0 + 3.9
    sb.rect(TX0, TY - rh, TX1, TY, 2, fill=None)
    sb.tx((TX0 + TX1) / 2, TY - rh / 2, "SWM BASIN #%s DATA" % n, 0.13, 0, "CM", font="b")
    y = TY - rh
    for (a, b) in rows:
        sb.rect(TX0, y - rh, TX1, y, 1)
        sb.line(split_x, y - rh, split_x, y, 1)
        sb.tx(TX0 + 0.08, y - rh / 2, a, 0.09, 0, "LM", font="n")
        sb.tx(split_x + 0.08, y - rh / 2, b, 0.09, 0, "LM", font="n")
        y -= rh
    sb.rect(TX0, y, TX1, TY, 3)
    npass = sum(1 for c in d.checks if c[0] == "PASS")
    nwarn = sum(1 for c in d.checks if c[0] == "WARN")
    nfail = sum(1 for c in d.checks if c[0] == "FAIL")
    y -= 0.25
    sb.tx(TX0, y, "VDOT DRAINAGE MANUAL CH. 11 CHECKS: %d PASS, %d WARN, %d FAIL" % (npass, nwarn, nfail), 0.09, 0, "LM", font="b")
    for c in [c for c in d.checks if c[0] in ("FAIL", "WARN")][:5]:
        y -= 0.17
        t_ = "%s - %s" % (c[0], c[1].upper())
        sb.tx(TX0 + 0.1, y, t_[:86], 0.075, 0, "LM", font="n")

    # legend
    ly = min(y - 0.45, 12.4)
    sb.tx(TX0, ly, "LEGEND", 0.11, 0, "LM", font="b")
    leg = [(LV_EXIST, 1, 2, "EXISTING CONTOUR"), (LV_PROP, 1, 0, "PROPOSED CONTOUR"), (LV_LIMIT, 1, 3, "GRADING LIMITS"),
           (LV_EMB, 3, 0, "TOP OF EMBANKMENT"), (LV_SHEET, 2, 4, "SECTION CUT LINE"), (SHEET_WATER, 1, 0, "WATER SURFACE ELEV.")]
    for i, (lay, w_, st_, s) in enumerate(leg):
        yy = ly - 0.3 - i * 0.26
        sb.line(TX0 + 0.1, yy, TX0 + 1.0, yy, w_, st_, lay)
        sb.tx(TX0 + 1.2, yy, s, 0.085, 0, "LM", font="n")
    if sp_poly:
        yy = ly - 0.3 - len(leg) * 0.26
        lb = [(TX0 + 0.1, yy - 0.08), (TX0 + 1.0, yy - 0.08), (TX0 + 1.0, yy + 0.08), (TX0 + 0.1, yy + 0.08)]
        sb.pl(lb, 1, 0, LV_SPILL, True)
        sb.hatch(lb, 45.0, 0.07, 0, LV_SPILL)
        sb.tx(TX0 + 1.2, yy, "EMERGENCY SPILLWAY", 0.085, 0, "LM", font="n")

    # ---------------- notes and scale bars
    import textwrap
    sb.tx(2.2, 2.5, "NOTES:", 0.11, 0, "LB", font="b")
    yy = 2.33
    for i, note in enumerate(SHEET_NOTES):
        for j, ln in enumerate(textwrap.wrap(note, 165)):
            sb.tx(2.2 if j == 0 else 2.42, yy, ("%d. " % (i + 1) + ln) if j == 0 else ln, 0.08, 0, "LT", font="n")
            yy -= 0.15
    for (x0_, lab, ft) in ((23.6, "VERTICAL SCALE", V), (26.0, "HORIZONTAL SCALE", H)):
        sb.rect(x0_, 1.2, x0_ + 2.3, 1.95, 1)
        sb.tx(x0_ + 1.15, 1.84, lab, 0.08, 0, "CM", font="n")
        _scale_bar(sb, x0_ + 0.15, 1.5, ft, None)

    meta = {"S": S, "H": H, "V": V, "n": n}
    return sb, bd, meta


def gz_at(prof, u):
    """Linear interpolation in a sampled [(u, z or None)] profile."""
    for i in range(1, len(prof)):
        (ua, za), (ub, zb) = prof[i - 1], prof[i]
        if ua <= u <= ub:
            if za is None or zb is None:
                return za if zb is None else zb
            return za + (zb - za) * (u - ua) / max(ub - ua, 1e-12)
    return None


def _runs_contig(samples, gap):
    out, cur = [], []
    for q in samples:
        if cur and q[0] - cur[-1][0] > gap:
            if len(cur) >= 2:
                out.append(cur)
            cur = []
        cur.append(q)
    if len(cur) >= 2:
        out.append(cur)
    return out


def _wl_symbol(sb, X, z, Fm):
    Y = Fm(0.0, z)[1]
    s = 0.06
    sb.pl([(X - s, Y + s * 1.6), (X + s, Y + s * 1.6), (X, Y)], 1, 0, SHEET_WATER, True)
    sb.line(X - s * 0.7, Y - 0.03, X + s * 0.7, Y - 0.03, 1, 0, SHEET_WATER)
    sb.line(X - s * 0.4, Y - 0.06, X + s * 0.4, Y - 0.06, 1, 0, SHEET_WATER)


def _scale_bar(sb, x, y, ft_per_in, title):
    """2" graphic scale (two 1" halves, white / black) with 0, 1x, 2x labels."""
    if title:
        sb.tx(x + 1.0, y + 0.16, title, 0.085, 0, "CB", font="n")
    sb.rect(x, y, x + 1.0, y + 0.07, 1, fill="w")
    sb.rect(x + 1.0, y, x + 2.0, y + 0.07, 1, fill="k")
    for k_, s in enumerate(("0", "%g'" % ft_per_in, "%g'" % (2 * ft_per_in))):
        sb.tx(x + k_ * 1.0, y - 0.06, s, 0.07, 0, "CT", font="n")


def _section_grid(sb, X0, Y0, W, Hh, u0, u1, zlo, zhi, H, V):
    mi_u = _nice_at_least(0.2 * H)
    ma_u = mi_u * 5
    mi_z = _nice_at_least(0.2 * V)
    ma_z = mi_z * 5
    k = int(math.ceil(u0 / mi_u))
    while k * mi_u <= u1 + 1e-9:
        u = k * mi_u
        X = X0 + (u - u0) / H
        major = abs(u / ma_u - round(u / ma_u)) < 1e-9
        sb.line(X, Y0, X, Y0 + Hh, 1 if major else 0, 0 if major else 1, LV_SHEET_GRID)
        if major:
            sb.tx(X, Y0 - 0.06, "%d'" % int(round(u)), 0.07, 0, "CT", LV_SHEET_GRID, occupy=False)
        k += 1
    k = int(math.ceil(zlo / mi_z))
    while k * mi_z <= zhi + 1e-9:
        z = k * mi_z
        Y = Y0 + (z - zlo) / V
        major = abs(z / ma_z - round(z / ma_z)) < 1e-9
        sb.line(X0, Y, X0 + W, Y, 1 if major else 0, 0 if major else 1, LV_SHEET_GRID)
        if major:
            sb.tx(X0 - 0.06, Y, "%d" % int(round(z)), 0.07, 0, "RM", LV_SHEET_GRID, occupy=False)
            sb.tx(X0 + W + 0.06, Y, "%d" % int(round(z)), 0.07, 0, "LM", LV_SHEET_GRID, occupy=False)
        k += 1
    sb.rect(X0, Y0, X0 + W, Y0 + Hh, 1, 0, LV_SHEET_GRID)


# ---------------------------------------------------------------- SVG / PDF
def plan_sheet_svg(prims, page_w, page_h):
    def esc(s):
        return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    sc = min(page_w / SHEET_W, page_h / SHEET_H)
    ox, oy = (page_w - SHEET_W * sc) / 2.0, (page_h - SHEET_H * sc) / 2.0
    o = ['<svg xmlns="http://www.w3.org/2000/svg" width="%gin" height="%gin" viewBox="0 0 %g %g">' % (page_w, page_h, page_w, page_h),
         '<rect x="0" y="0" width="%g" height="%g" fill="#ffffff"/>' % (page_w, page_h),
         '<g transform="translate(%.4f,%.4f) scale(%.6f)" stroke-linecap="round" stroke-linejoin="round" '
         'font-family="Arial, Helvetica, sans-serif">' % (ox, oy, sc)]
    fills = {"k": None, "w": "#ffffff", "g": "#d0d0d0"}
    for pr in prims:
        kind = pr[0]
        if kind == "pl":
            _, pts, w, style, layer, closed, fill = pr
            col = SHEET_SVG_COL.get(layer, "#000000")
            fc = "none" if fill is None else (col if fill == "k" else fills[fill])
            d_ = " ".join("%.4f,%.4f" % (x, SHEET_H - y) for (x, y) in pts)
            dash = (' stroke-dasharray="%s"' % SHEET_DASH[style]) if style in SHEET_DASH else ""
            sw = 0.003 + 0.0035 * w
            o.append('<%s points="%s" fill="%s" stroke="%s" stroke-width="%.4f"%s/>' %
                     ("polygon" if closed else "polyline", d_, fc, col, sw, dash))
        elif kind == "el":
            _, cx, cy, rx, ry, w, layer, fill = pr
            col = SHEET_SVG_COL.get(layer, "#000000")
            fc = "none" if fill is None else (col if fill == "k" else fills[fill])
            o.append('<ellipse cx="%.4f" cy="%.4f" rx="%.4f" ry="%.4f" fill="%s" stroke="%s" stroke-width="%.4f"/>' %
                     (cx, SHEET_H - cy, rx, ry, fc, col, 0.003 + 0.0035 * w))
        else:
            _, x, y, s, h, rot, just, layer, font = pr
            col = SHEET_SVG_COL.get(layer, "#000000")
            anc = {"L": "start", "C": "middle", "R": "end"}[just[0]]
            Y = SHEET_H - y
            # baseline offsets (cap height ~ 0.716 em for Arial): top / middle / bottom
            fs = h / 0.716
            dy = {"T": h, "M": h / 2.0, "B": 0.0}[just[1]]
            tr = (' transform="rotate(%.3f %.4f %.4f)"' % (-rot, x, Y)) if abs(rot) > 1e-6 else ""
            sty = ' font-style="italic"' if font == "i" else (' font-weight="bold"' if font == "b" else "")
            o.append('<text x="%.4f" y="%.4f" font-size="%.4f" text-anchor="%s" fill="%s" stroke="none"%s%s>%s</text>' %
                     (x, Y + dy, fs, anc, col, sty, tr, esc(s)))
    o.append("</g></svg>")
    return "\n".join(o)


def write_plan_sheet_pdf(prims, pdf_path, size_name):
    """Returns (True, pdf_path) or (False, html_path) when no headless browser is available."""
    import os
    import shutil
    import tempfile
    pw, ph = SHEET_PAGES.get(size_name, (SHEET_W, SHEET_H))
    svg = plan_sheet_svg(prims, pw, ph)
    html = ("<!DOCTYPE html><html><head><meta charset='utf-8'><title>SWM Basin Plan Sheet</title><style>"
            "@page{size:%gin %gin;margin:0}html,body{margin:0;padding:0;background:#fff}svg{display:block}"
            "</style></head><body>%s</body></html>" % (pw, ph, svg))
    work = tempfile.mkdtemp(prefix="swm_sheet_")
    try:
        hp = os.path.join(work, "SWM_Plan_Sheet.html")
        with open(hp, "w", encoding="utf-8") as fh:
            fh.write(html)
        if html_to_pdf(hp, os.path.abspath(pdf_path)):
            return True, os.path.abspath(pdf_path)
        alt = os.path.splitext(os.path.abspath(pdf_path))[0] + ".html"
        with open(alt, "w", encoding="utf-8") as fh:
            fh.write(html)
        return False, alt
    finally:
        shutil.rmtree(work, ignore_errors=True)


def sheet_border_path(p):
    import os
    fp = str(p.get("sh_border", "") or "").strip().strip('"')
    if fp:
        return fp
    here = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    return os.path.join(here, SHEET_BORDER_FILE)


# ---------------------------------------------------------------- DGN sheet model
class SheetDgnWriter(MstnWriter):
    """Writes the sheet primitives into a new sheet model at plot scale S (1 sheet inch = S ft)."""

    TEXT_JUST = {"LT": "eLeftTop", "LM": "eLeftMiddle", "LB": "eLeftBaseline", "CT": "eCenterTop", "CM": "eCenterMiddle",
                 "CB": "eCenterBaseline", "RT": "eRightTop", "RM": "eRightMiddle", "RB": "eRightBaseline"}

    def __init__(self, unit_name, model_name):
        self.dgnFile = ISessionMgr.GetActiveDgnFile()
        self._levels, self._colors, self._itypes = {}, {}, {}
        self._ilib, self._ilibs = None, []
        self.water_data = self.item_data = None
        self.item_errors = self.item_ok = 0
        self.last_item_error = ""
        self.unit_name = unit_name
        name, k = model_name, 2
        while self.dgnFile.FindModelIdByName(name) >= 0:
            name = "%s (%d)" % (model_name, k)
            k += 1
        self.name = name
        model = None
        try:
            model = self.dgnFile.CreateNewModel(MsPyDgnModelStatus(), name, DgnModelType.eSheet, False)
        except Exception:
            model = None
        if model is None:
            model = self.dgnFile.CreateNewModel(MsPyDgnModelStatus(), name, DgnModelType.eNormal, False)
        if model is None:
            raise RuntimeError("Could not create the sheet model '%s'." % name)
        self.model = model
        self.modelRef = model
        info = model.GetModelInfo()
        ft_m = 1200.0 / 3937.0 if unit_name.startswith("US") else 0.3048
        self.k = info.GetUorPerMeter() * ft_m
        try:
            self.go = info.GetGlobalOrigin()
        except Exception:
            self.go = DPoint3d(0.0, 0.0, 0.0)
        self.border_note = ""

    def P(self, x, y):
        f = self.S * self.k
        return DPoint3d(x * f + self.go.x, y * f + self.go.y, 0.0)

    def _finish(self, eeh, layer, weight=0, style=0):
        setter = ElementPropertiesSetter()
        setter.SetLevel(self.level_id(LV_SHEET_WSEL if layer == SHEET_WATER else layer))
        setter.SetColor(COLOR_BYLEVEL)
        setter.SetWeight(int(weight))
        try:
            setter.SetLinestyle(int(style), None)
        except Exception:
            pass
        setter.Apply(eeh)
        eeh.AddToModel()

    def copy_border(self, path):
        """Copy the VDOT border cell + tags into the sheet model, scaled to S and placed with its plot shape at 0,0."""
        import os
        if not path or not os.path.isfile(path):
            self.border_note = "border DGN not found (%s) - built-in border used" % path
            return False
        try:
            doc = DgnDocument.CreateForLocalFile(path)
            sf = DgnFile(doc, DgnFileOpenMode.eReadOnly)
            sf.LoadDgnFile()
            smodel = sf.LoadRootModelById(sf.GetDefaultModelId(), True)[1]
            sf.FillSectionsInModel(smodel)
            sinfo = smodel.GetModelInfo()
            sk = sinfo.GetUorPerMeter() * (1200.0 / 3937.0 if self.unit_name.startswith("US") else 0.3048)
            cp = ElementCopyContext(self.model)
            n = 0
            for er in smodel.GetGraphicElements():
                eeh = EditElementHandle(er, smodel)
                if cp.DoCopy(eeh) == 0:
                    n += 1
            if n == 0:
                raise RuntimeError("no border elements copied")
            s = self.S / BORDER_FT_PER_IN * self.k / sk
            ox, oy = BORDER_ORIGIN_FT[0] * sk, BORDER_ORIGIN_FT[1] * sk
            t = Transform.FromRowValues(s, 0, 0, self.go.x - s * ox, 0, s, 0, self.go.y - s * oy, 0, 0, 1, 0)
            for er in list(self.model.GetGraphicElements()):
                eeh = EditElementHandle(er, self.model)
                eeh.GetHandler().ApplyTransform(eeh, TransformInfo(t))
                eeh.ReplaceInModel(er)
            self.border_note = "border copied from %s" % os.path.basename(path)
            return True
        except Exception as ex:
            self.border_note = "border copy failed (%s) - built-in border used" % ex
            for er in list(self.model.GetGraphicElements()):
                try:
                    EditElementHandle(er, self.model).DeleteFromModel()
                except Exception:
                    pass
            return False

    def write_prims(self, prims):
        font = DgnFontManager.GetDefaultTrueTypeFont()
        f = self.S * self.k
        n = 0
        for pr in prims:
            kind = pr[0]
            if kind == "pl":
                _, pts, w, style, layer, closed, fill = pr
                if closed:
                    arr = DPoint3dArray()
                    for (x, y) in pts + [pts[0]]:
                        arr.append(self.P(x, y))
                    eeh = EditElementHandle()
                    if ShapeHandler.CreateShapeElement(eeh, None, arr, False, self.model) != BentleyStatus.eSUCCESS:
                        continue
                    if fill == "k":
                        try:
                            eeh.GetHandler().AddSolidFill(eeh, None, True)
                        except Exception:
                            pass
                    self._finish(eeh, layer, w, style)
                    n += 1
                    continue
                for i0 in range(0, len(pts) - 1, 4000):
                    chunk = pts[i0:i0 + 4001]
                    if len(chunk) < 2:
                        continue
                    arr = DPoint3dArray()
                    for (x, y) in chunk:
                        arr.append(self.P(x, y))
                    eeh = EditElementHandle()
                    if LineStringHandler.CreateLineStringElement(eeh, None, arr, False, self.model) == BentleyStatus.eSUCCESS:
                        self._finish(eeh, layer, w, style)
                        n += 1
            elif kind == "el":
                _, cx, cy, rx, ry, w, layer, fill = pr
                eeh = EditElementHandle()
                st = EllipseHandler.CreateEllipseElement(eeh, None, self.P(cx, cy), rx * f, ry * f, 0.0, False, self.model)
                if st != BentleyStatus.eSUCCESS:
                    continue
                if fill == "k":
                    try:
                        eeh.GetHandler().AddSolidFill(eeh, None, True)
                    except Exception:
                        pass
                self._finish(eeh, layer, w, 0)
                n += 1
            else:
                _, x, y, s, h, rot, just, layer, ft = pr
                th = h * f
                tbp = TextBlockProperties.Create(self.model)
                pp = ParagraphProperties.Create(self.model)
                pp.SetJustification(getattr(TextElementJustification, self.TEXT_JUST.get(just, "eLeftBaseline")))
                rp = RunProperties.Create(font, DPoint2d(th, th), self.model)
                if ft == "i":
                    try:
                        rp.SetIsItalic(True)
                    except Exception:
                        pass
                elif ft == "b":
                    try:
                        rp.SetIsBold(True)
                    except Exception:
                        pass
                tb = TextBlock(tbp, pp, rp, self.model)
                tb.AppendText(s)
                tb.SetUserOrigin(self.P(x, y))
                if abs(rot) > 1e-6:
                    tb.SetOrientation(RotMatrix.FromAxisAndRotationAngle(2, math.radians(rot)))
                tb.PerformLayout()
                eeh = EditElementHandle()
                if TextHandlerBase.CreateElement(eeh, None, tb) == TextBlockToElementResult.eTEXTBLOCK_TO_ELEMENT_RESULT_Success:
                    self._finish(eeh, layer, 1 if ft == "b" else 0, 0)
                    n += 1
        return n


def write_plan_sheet_dgn(sb, bd, meta, p, unit_name):
    """Create the sheet model. Returns (model name, element count, border note)."""
    w = SheetDgnWriter(unit_name, "SWM Basin %s Sheet" % meta["n"])
    w.S = float(meta["S"])
    if not w.copy_border(sheet_border_path(p)):
        w.write_prims(bd.prims)
    n = w.write_prims(sb.prims)
    return w.name, n, w.border_note


# ==========================================================================
#  Entry point
# ==========================================================================
def _mstn_pump():
    try:
        PyCadInputQueue.PythonMainLoop()
    except Exception:
        pass


def main():
    app = QApplication.instance()
    if app is None:
        app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    if HAVE_MSTN:
        pump = QTimer()
        pump.timeout.connect(_mstn_pump)
        pump.start(16)          # ~60 Hz keeps MicroStation responsive without pegging a CPU core
        win._pump = pump
    app.exec_()


if __name__ == "__main__":
    main()
