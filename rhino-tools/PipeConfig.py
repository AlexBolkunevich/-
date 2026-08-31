# -*- coding: utf-8 -*-
import Rhino
import Rhino.Geometry as rg
import scriptcontext as sc
import rhinoscriptsyntax as rs
import Eto.Drawing as drawing
import Eto.Forms as forms
import math

LAYER_PIPE = "PipeConfigurator_Preview"
LAYER_FLANGE = "PipeConfigurator_Preview_Flange"
LAYER_GUSSET = "PipeConfigurator_Preview_Gusset"

# Типовые размеры труб (округлённые, распространённые на практике;
# для регламентированных проектов сверяйте с актуальным ГОСТ/DIN).
# Круглая: для каждого диаметра — несколько ходовых толщин стенки.
_ROUND_BASE = [
    (10, [1.0, 1.5]),
    (13, [1.0, 1.5]),
    (16, [1.5, 2.0]),
    (18, [1.5, 2.0]),
    (20, [1.5, 2.0, 2.5]),
    (22, [1.5, 2.0]),
    (25, [1.5, 2.0, 2.5]),
    (28, [1.5, 2.0, 2.5]),
    (32, [1.5, 2.0, 2.5, 3.0]),
    (35, [2.0, 2.5]),
    (38, [2.0, 2.5, 3.0]),
    (40, [2.0, 2.5, 3.0]),
    (45, [2.0, 2.5, 3.0]),
    (48, [2.0, 2.5, 3.0, 3.5]),
    (50, [2.0, 2.5, 3.0, 3.5]),
    (51, [2.5, 3.0]),
    (57, [2.5, 3.0, 3.5, 4.0]),
    (60, [2.5, 3.0, 3.5]),
    (63, [2.5, 3.0, 3.5]),
    (70, [2.5, 3.0, 3.5]),
    (76, [3.0, 3.5, 4.0]),
    (80, [3.0, 3.5, 4.0]),
    (89, [3.0, 3.5, 4.0, 5.0, 6.0]),
    (95, [3.5, 4.0, 5.0]),
    (102, [3.5, 4.0, 5.0]),
    (108, [3.5, 4.0, 5.0, 6.0]),
    (114, [3.5, 4.0, 4.5, 5.0, 6.0]),
    (121, [4.0, 4.5, 5.0]),
    (127, [4.0, 4.5, 5.0]),
    (133, [4.0, 4.5, 5.0, 6.0]),
    (140, [4.0, 4.5, 5.0, 6.0]),
    (152, [4.0, 4.5, 5.0, 6.0]),
    (159, [4.0, 4.5, 5.0, 6.0, 7.0]),
    (168, [4.0, 5.0, 6.0, 7.0]),
    (180, [5.0, 6.0]),
    (194, [5.0, 6.0, 7.0]),
    (219, [5.0, 6.0, 7.0, 8.0]),
    (245, [6.0, 7.0, 8.0]),
    (273, [6.0, 7.0, 8.0, 9.0]),
    (299, [7.0, 8.0, 9.0]),
    (325, [7.0, 8.0, 9.0, 10.0]),
]

ROUND_PRESETS = []
for _d, _ts in _ROUND_BASE:
    for _t in _ts:
        ROUND_PRESETS.append((u"{0} x {1}".format(_d, _t), _d, _t))

# Водогазопроводные трубы (Ду / условный проход), ГОСТ 3262-75, табл. 1.
# Для каждого Ду — три серии толщины стенки: Л (лёгкая), О (обыкновенная), У (усиленная).
# (Ду, наружный диаметр D, Т лёгкая, Т обыкновенная, Т усиленная)
_DY_BASE = [
    (6, 10.2, 1.8, 2.0, 2.5),
    (8, 13.5, 2.0, 2.2, 2.8),
    (10, 17.0, 2.0, 2.2, 2.8),
    (15, 21.3, 2.5, 2.8, 3.2),
    (20, 26.8, 2.5, 2.8, 3.2),
    (25, 33.5, 2.8, 3.2, 4.0),
    (32, 42.3, 2.8, 3.2, 4.0),
    (40, 48.0, 3.0, 3.5, 4.0),
    (50, 60.0, 3.0, 3.5, 4.5),
    (65, 75.5, 3.2, 4.0, 4.5),
    (80, 88.5, 3.5, 4.0, 4.5),
    (90, 101.3, 3.5, 4.0, 4.5),
    (100, 114.0, 4.0, 4.5, 5.0),
    (125, 140.0, 4.0, 4.5, 5.5),
    (150, 165.0, 4.0, 4.5, 5.5),
]

DY_PRESETS = []
for _dy, _d, _t_l, _t_o, _t_u in _DY_BASE:
    DY_PRESETS.append((u"Ду{0} Л  {1}x{2}".format(_dy, _d, _t_l), _d, _t_l))
    DY_PRESETS.append((u"Ду{0} О  {1}x{2}".format(_dy, _d, _t_o), _d, _t_o))
    DY_PRESETS.append((u"Ду{0} У  {1}x{2}".format(_dy, _d, _t_u), _d, _t_u))

ROUND_PRESETS = ROUND_PRESETS + DY_PRESETS

# Квадратная профильная: для каждого размера — несколько ходовых толщин стенки.
_SQUARE_BASE = [
    (10, [1.0, 1.5]),
    (15, [1.0, 1.5, 2.0]),
    (20, [1.5, 2.0]),
    (25, [1.5, 2.0, 2.5]),
    (30, [1.5, 2.0, 2.5]),
    (35, [2.0, 2.5]),
    (40, [2.0, 2.5, 3.0]),
    (45, [2.0, 2.5, 3.0]),
    (50, [2.0, 2.5, 3.0, 4.0]),
    (60, [2.0, 2.5, 3.0, 4.0]),
    (70, [3.0, 4.0]),
    (80, [3.0, 4.0, 5.0]),
    (90, [3.0, 4.0, 5.0]),
    (100, [3.0, 4.0, 5.0, 6.0]),
    (120, [4.0, 5.0, 6.0]),
    (140, [4.0, 5.0, 6.0]),
    (150, [5.0, 6.0]),
    (160, [5.0, 6.0]),
    (180, [6.0, 8.0]),
    (200, [6.0, 8.0]),
]

SQUARE_PRESETS = []
for _s, _ts in _SQUARE_BASE:
    for _t in _ts:
        SQUARE_PRESETS.append((u"{0}x{0} x {1}".format(_s, _t), _s, _t))

# Прямоугольная профильная: для каждого размера — несколько ходовых толщин стенки.
_RECT_BASE = [
    (20, 10, [1.5]),
    (25, 15, [1.5, 2.0]),
    (30, 15, [1.5, 2.0]),
    (30, 20, [1.5, 2.0]),
    (40, 20, [1.5, 2.0, 2.5]),
    (40, 25, [2.0, 2.5]),
    (50, 25, [2.0, 2.5, 3.0]),
    (50, 30, [2.0, 2.5, 3.0]),
    (60, 30, [2.0, 2.5, 3.0]),
    (60, 40, [2.0, 2.5, 3.0, 4.0]),
    (70, 40, [2.5, 3.0]),
    (80, 40, [3.0, 4.0]),
    (80, 60, [3.0, 4.0]),
    (90, 50, [3.0, 4.0]),
    (100, 50, [3.0, 4.0, 5.0]),
    (100, 60, [3.0, 4.0, 5.0]),
    (120, 60, [3.0, 4.0, 5.0]),
    (120, 80, [4.0, 5.0]),
    (140, 80, [4.0, 5.0]),
    (150, 100, [4.0, 5.0, 6.0]),
    (160, 80, [4.0, 5.0]),
    (180, 100, [5.0, 6.0]),
    (200, 100, [5.0, 6.0]),
    (200, 120, [6.0, 8.0]),
]

RECT_PRESETS = []
for _w, _h, _ts in _RECT_BASE:
    for _t in _ts:
        RECT_PRESETS.append((u"{0}x{1} x {2}".format(_w, _h, _t), _w, _h, _t))


# Фланцы стальные плоские приварные, ГОСТ 12820-80, табл. 1-5.
# (Ду, Ру, D — наружный диаметр, Dб — окружность болтов, d — диаметр отверстия, n — кол-во, b — толщина)
_FLANGE_BASE = [
    # Ду,  Ру,     D,    Dб,   d,   n,  b
    (15,  u"1/2.5", 80,   55,  11,  4,   8),
    (15,  u"6",     80,   55,  11,  4,  10),
    (15,  u"10",    95,   65,  14,  4,  10),
    (15,  u"16",    95,   65,  14,  4,  12),
    (15,  u"25",    95,   65,  14,  4,  14),

    (20,  u"1/2.5", 90,   65,  11,  4,  10),
    (20,  u"6",     90,   65,  11,  4,  12),
    (20,  u"10",   105,   75,  14,  4,  12),
    (20,  u"16",   105,   75,  14,  4,  14),
    (20,  u"25",   105,   75,  14,  4,  16),

    (25,  u"1/2.5", 100,   75,  11,  4,  10),
    (25,  u"6",     100,   75,  11,  4,  12),
    (25,  u"10",    115,   85,  14,  4,  12),
    (25,  u"16",    115,   85,  14,  4,  16),
    (25,  u"25",    115,   85,  14,  4,  16),

    (32,  u"1/2.5", 120,   90,  14,  4,  10),
    (32,  u"6",     120,   90,  14,  4,  13),
    (32,  u"10",    135,  100,  18,  4,  14),
    (32,  u"16",    135,  100,  18,  4,  16),
    (32,  u"25",    135,  100,  18,  4,  18),

    (40,  u"1/2.5", 130,  100,  14,  4,  10),
    (40,  u"6",     130,  100,  14,  4,  13),
    (40,  u"10",    145,  110,  18,  4,  15),
    (40,  u"16",    145,  110,  18,  4,  17),
    (40,  u"25",    145,  110,  18,  4,  19),

    (50,  u"1/2.5", 140,  110,  14,  4,  10),
    (50,  u"6",     140,  110,  14,  4,  13),
    (50,  u"10",    160,  125,  18,  4,  15),
    (50,  u"16",    160,  125,  18,  4,  19),
    (50,  u"25",    160,  125,  18,  4,  21),

    (65,  u"1/2.5", 160,  130,  14,  4,  11),
    (65,  u"6",     160,  130,  14,  4,  13),
    (65,  u"10",    180,  145,  18,  4,  17),
    (65,  u"16",    180,  145,  18,  4,  21),
    (65,  u"25",    180,  145,  18,  8,  21),

    (80,  u"1/2.5", 185,  150,  18,  4,  11),
    (80,  u"6",     185,  150,  18,  4,  15),
    (80,  u"10",    195,  160,  18,  4,  17),
    (80,  u"16",    195,  160,  18,  4,  21),
    (80,  u"25",    195,  160,  18,  8,  23),

    (100, u"1/2.5", 205,  170,  18,  4,  11),
    (100, u"6",     205,  170,  18,  4,  15),
    (100, u"10",    215,  180,  18,  8,  19),
    (100, u"16",    215,  180,  18,  8,  23),
    (100, u"25",    230,  190,  22,  8,  25),

    (125, u"1/2.5", 235,  200,  18,  8,  13),
    (125, u"6",     235,  200,  18,  8,  17),
    (125, u"10",    245,  210,  18,  8,  21),
    (125, u"16",    245,  210,  18,  8,  25),
    (125, u"25",    270,  220,  26,  8,  27),

    (150, u"1/2.5", 260,  225,  18,  8,  13),
    (150, u"6",     260,  225,  18,  8,  17),
    (150, u"10",    280,  240,  22,  8,  21),
    (150, u"16",    280,  240,  22,  8,  25),
    (150, u"25",    300,  250,  26,  8,  27),
]

FLANGE_PRESETS = []
for _dy, _pu, _d, _db, _dh, _n, _b in _FLANGE_BASE:
    _label = u"Ду{0} Ру{1}  D{2} Dб{3} d{4} n{5} b{6}".format(_dy, _pu, _d, _db, _dh, _n, _b)
    FLANGE_PRESETS.append((_label, _d, _db, _dh, _n, _b))


def ensure_preview_layers():
    if not rs.IsLayer(LAYER_PIPE):
        rs.AddLayer(LAYER_PIPE, (70, 150, 190))
    if not rs.IsLayer(LAYER_FLANGE):
        rs.AddLayer(LAYER_FLANGE, (240, 165, 60))
    if not rs.IsLayer(LAYER_GUSSET):
        rs.AddLayer(LAYER_GUSSET, (120, 200, 90))


def clear_preview_layers():
    for name in (LAYER_PIPE, LAYER_FLANGE, LAYER_GUSSET):
        if rs.IsLayer(name):
            ids = rs.ObjectsByLayer(name)
            if ids:
                rs.DeleteObjects(ids)


def clamp_angle(a):
    return max(min(a, 80.0), -80.0)


def cutting_box(plane, size):
    big = size * 50.0
    return rg.Box(plane, rg.Interval(-big, big), rg.Interval(-big, big), rg.Interval(0.0, big)).ToBrep()


def make_rect(size_x, size_y, fillet_radius, z_offset=0):
    rect = rg.Rectangle3d(rg.Plane.WorldXY, size_x, size_y)
    curve = rect.ToNurbsCurve()
    curve.Translate(rg.Vector3d(-size_x / 2.0, -size_y / 2.0, z_offset))
    if fillet_radius > 0 and fillet_radius < min(size_x, size_y) / 2.0:
        filleted = rg.Curve.CreateFilletCornersCurve(curve, fillet_radius, 0.01, 0.01)
        if filleted:
            curve = filleted
    return curve


def circle_curve(radius, z_offset=0):
    c = rg.Circle(rg.Plane.WorldXY, radius)
    crv = c.ToNurbsCurve()
    crv.Translate(rg.Vector3d(0, 0, z_offset))
    return crv


def profile_at(profile_curve, rail, t):
    ok, frame = rail.PerpendicularFrameAt(t)
    if not ok:
        frame = rg.Plane.WorldXY
    xform = rg.Transform.PlaneToPlane(rg.Plane.WorldXY, frame)
    oriented = profile_curve.DuplicateCurve()
    oriented.Transform(xform)
    return oriented


def build_hollow_tube_on_curve(outer_profile, inner_profile, rail, tol=0.05):
    t0 = rail.Domain.Min
    t1 = rail.Domain.Max
    outer_c0 = profile_at(outer_profile, rail, t0)
    outer_c1 = profile_at(outer_profile, rail, t1)
    outer_wall = rg.Brep.CreateFromSweep(rail, outer_c0, True, tol)
    if not outer_wall:
        return None
    pieces = list(outer_wall)

    if inner_profile:
        inner_c0 = profile_at(inner_profile, rail, t0)
        inner_c1 = profile_at(inner_profile, rail, t1)
        inner_wall = rg.Brep.CreateFromSweep(rail, inner_c0, True, tol)
        if inner_wall:
            pieces += list(inner_wall)
        cap0 = rg.Brep.CreatePlanarBreps([outer_c0, inner_c0], tol)
        cap1 = rg.Brep.CreatePlanarBreps([outer_c1, inner_c1], tol)
    else:
        cap0 = rg.Brep.CreatePlanarBreps([outer_c0], tol)
        cap1 = rg.Brep.CreatePlanarBreps([outer_c1], tol)

    if cap0:
        pieces += list(cap0)
    if cap1:
        pieces += list(cap1)

    joined = rg.Brep.JoinBreps(pieces, tol)
    if not joined:
        return pieces
    for b in joined:
        if b.SolidOrientation == rg.BrepSolidOrientation.Inward:
            b.Flip()
    return list(joined)


def build_hollow_extrusion(outer_curve, inner_curve, length, tol=0.05):
    outer_ext = rg.Extrusion.Create(outer_curve, length, False)
    outer_wall = outer_ext.ToBrep() if outer_ext else None
    if not outer_wall:
        return None
    pieces = [outer_wall]

    top_outer = outer_curve.DuplicateCurve()
    top_outer.Translate(rg.Vector3d(0, 0, length))

    if inner_curve:
        inner_ext = rg.Extrusion.Create(inner_curve, length, False)
        inner_wall = inner_ext.ToBrep() if inner_ext else None
        if inner_wall:
            pieces.append(inner_wall)
        top_inner = inner_curve.DuplicateCurve()
        top_inner.Translate(rg.Vector3d(0, 0, length))
        cap0 = rg.Brep.CreatePlanarBreps([outer_curve, inner_curve], tol)
        cap1 = rg.Brep.CreatePlanarBreps([top_outer, top_inner], tol)
    else:
        cap0 = rg.Brep.CreatePlanarBreps([outer_curve], tol)
        cap1 = rg.Brep.CreatePlanarBreps([top_outer], tol)

    if cap0:
        pieces += list(cap0)
    if cap1:
        pieces += list(cap1)

    joined = rg.Brep.JoinBreps(pieces, tol)
    if not joined:
        return pieces
    for b in joined:
        if b.SolidOrientation == rg.BrepSolidOrientation.Inward:
            b.Flip()
    return list(joined)


# ---------------------------------------------------------------
# построение трубы + плоскостей/направлений на торцах (для заглушек)
# ---------------------------------------------------------------

def build_round(L, D, T, A1, A2, use_curve, rail, extra_start=0.0, extra_end=0.0):
    outer_r = D / 2.0
    inner_r = outer_r - T if T > 0 else 0.0

    if use_curve and rail:
        pipe_rail = rail
        if extra_start > 0.001 or extra_end > 0.001:
            try:
                dup = rail.DuplicateCurve()
                if extra_start > 0.001:
                    dup.Extend(rg.CurveEnd.Start, rg.CurveExtensionStyle.Line, extra_start)
                if extra_end > 0.001:
                    dup.Extend(rg.CurveEnd.End, rg.CurveExtensionStyle.Line, extra_end)
                pipe_rail = dup
            except Exception:
                pipe_rail = rail

        outer_c = circle_curve(outer_r)
        if T <= 0 or inner_r <= 0:
            oriented0 = profile_at(outer_c, pipe_rail, pipe_rail.Domain.Min)
            oriented1 = profile_at(outer_c, pipe_rail, pipe_rail.Domain.Max)
            swept = rg.Brep.CreateFromSweep(pipe_rail, oriented0, True, 0.05)
            pieces = list(swept) if swept else []
            cap0 = rg.Brep.CreatePlanarBreps([oriented0], 0.05)
            cap1 = rg.Brep.CreatePlanarBreps([oriented1], 0.05)
            if cap0:
                pieces += list(cap0)
            if cap1:
                pieces += list(cap1)
            joined = rg.Brep.JoinBreps(pieces, 0.05)
            breps = list(joined) if joined else pieces
        else:
            inner_c = circle_curve(inner_r)
            breps = build_hollow_tube_on_curve(outer_c, inner_c, pipe_rail) or []

        t0, t1 = rail.Domain.Min, rail.Domain.Max
        tan0, tan1 = rail.TangentAt(t0), rail.TangentAt(t1)
        plane0 = rg.Plane(rail.PointAtStart, tan0)
        plane1 = rg.Plane(rail.PointAtEnd, tan1)
        return breps, plane0, -tan0, plane1, tan1

    a1 = clamp_angle(A1)
    a2 = clamp_angle(A2)
    need_cut = abs(a1) > 0.01 or abs(a2) > 0.01

    if not need_cut:
        path = rg.LineCurve(rg.Point3d(0, 0, -extra_start), rg.Point3d(0, 0, L + extra_end))
        outer_breps = rg.Brep.CreatePipe(path, outer_r, False, rg.PipeCapMode.Flat, True, 0.01, 0.01)
        if T <= 0 or inner_r <= 0:
            result = list(outer_breps) if outer_breps else []
        else:
            inner_breps = rg.Brep.CreatePipe(path, inner_r, False, rg.PipeCapMode.Flat, True, 0.01, 0.01)
            diff = rg.Brep.CreateBooleanDifference(outer_breps, inner_breps, 0.1) if (outer_breps and inner_breps) else None
            result = list(diff) if diff else (list(outer_breps) if outer_breps else [])
        plane_start = rg.Plane(rg.Point3d(0, 0, 0), rg.Vector3d(0, 0, 1))
        plane_end = rg.Plane(rg.Point3d(0, 0, L), rg.Vector3d(0, 0, -1))
        return result, plane_start, rg.Vector3d(0, 0, -1), plane_end, rg.Vector3d(0, 0, 1)

    margin1 = D * math.tan(math.radians(abs(a1))) + D + extra_start
    margin2 = D * math.tan(math.radians(abs(a2))) + D + extra_end
    path = rg.LineCurve(rg.Point3d(0, 0, -margin1), rg.Point3d(0, 0, L + margin2))

    outer_breps = rg.Brep.CreatePipe(path, outer_r, False, rg.PipeCapMode.Flat, True, 0.01, 0.01)
    if T <= 0 or inner_r <= 0:
        solid = list(outer_breps) if outer_breps else []
    else:
        inner_breps = rg.Brep.CreatePipe(path, inner_r, False, rg.PipeCapMode.Flat, True, 0.01, 0.01)
        diff = rg.Brep.CreateBooleanDifference(outer_breps, inner_breps, 0.1) if (outer_breps and inner_breps) else None
        solid = list(diff) if diff else (list(outer_breps) if outer_breps else [])

    normal_start = rg.Vector3d(0, 0, 1)
    normal_start.Rotate(math.radians(a1), rg.Vector3d.XAxis)
    plane_start = rg.Plane(rg.Point3d(0, 0, 0), normal_start)
    normal_end = rg.Vector3d(0, 0, -1)
    normal_end.Rotate(math.radians(a2), rg.Vector3d.XAxis)
    plane_end = rg.Plane(rg.Point3d(0, 0, L), normal_end)

    cut_plane_start = rg.Plane(rg.Point3d(0, 0, 0) - normal_start * extra_start, normal_start)
    cut_plane_end = rg.Plane(rg.Point3d(0, 0, L) - normal_end * extra_end, normal_end)

    result = solid
    if result:
        step1 = rg.Brep.CreateBooleanIntersection(result, [cutting_box(cut_plane_start, D)], 0.1)
        if step1:
            result = list(step1)
            step2 = rg.Brep.CreateBooleanIntersection(result, [cutting_box(cut_plane_end, D)], 0.1)
            if step2:
                result = list(step2)

    return result, plane_start, -normal_start, plane_end, -normal_end


def build_rect(L, W, H, T, R, A1, A2, use_curve, rail, extra_start=0.0, extra_end=0.0):
    cross = max(W, H)

    if use_curve and rail:
        pipe_rail = rail
        if extra_start > 0.001 or extra_end > 0.001:
            try:
                dup = rail.DuplicateCurve()
                if extra_start > 0.001:
                    dup.Extend(rg.CurveEnd.Start, rg.CurveExtensionStyle.Line, extra_start)
                if extra_end > 0.001:
                    dup.Extend(rg.CurveEnd.End, rg.CurveExtensionStyle.Line, extra_end)
                pipe_rail = dup
            except Exception:
                pipe_rail = rail

        outer_c = make_rect(W, H, R)
        if T <= 0 or T * 2 >= min(W, H):
            oriented0 = profile_at(outer_c, pipe_rail, pipe_rail.Domain.Min)
            oriented1 = profile_at(outer_c, pipe_rail, pipe_rail.Domain.Max)
            swept = rg.Brep.CreateFromSweep(pipe_rail, oriented0, True, 0.05)
            pieces = list(swept) if swept else []
            cap0 = rg.Brep.CreatePlanarBreps([oriented0], 0.05)
            cap1 = rg.Brep.CreatePlanarBreps([oriented1], 0.05)
            if cap0:
                pieces += list(cap0)
            if cap1:
                pieces += list(cap1)
            joined = rg.Brep.JoinBreps(pieces, 0.05)
            breps = list(joined) if joined else pieces
        else:
            inner_w = W - 2 * T
            inner_h = H - 2 * T
            inner_r = max(R - T, 0.0)
            inner_c = make_rect(inner_w, inner_h, inner_r)
            breps = build_hollow_tube_on_curve(outer_c, inner_c, pipe_rail) or []

        t0, t1 = rail.Domain.Min, rail.Domain.Max
        tan0, tan1 = rail.TangentAt(t0), rail.TangentAt(t1)
        plane0 = rg.Plane(rail.PointAtStart, tan0)
        plane1 = rg.Plane(rail.PointAtEnd, tan1)
        return breps, plane0, -tan0, plane1, tan1

    a1 = clamp_angle(A1)
    a2 = clamp_angle(A2)
    need_cut = abs(a1) > 0.01 or abs(a2) > 0.01

    if not need_cut:
        outer_curve = make_rect(W, H, R, -extra_start)
        total_len = extra_start + L + extra_end
        if T <= 0 or T * 2 >= min(W, H):
            ext = rg.Extrusion.Create(outer_curve, total_len, True)
            brep = ext.ToBrep() if ext else None
            result = [brep] if brep else []
        else:
            inner_w = W - 2 * T
            inner_h = H - 2 * T
            inner_r = max(R - T, 0.0)
            inner_curve = make_rect(inner_w, inner_h, inner_r, -extra_start)
            result = build_hollow_extrusion(outer_curve, inner_curve, total_len) or []
        plane_start = rg.Plane(rg.Point3d(0, 0, 0), rg.Vector3d(0, 0, 1))
        plane_end = rg.Plane(rg.Point3d(0, 0, L), rg.Vector3d(0, 0, -1))
        return result, plane_start, rg.Vector3d(0, 0, -1), plane_end, rg.Vector3d(0, 0, 1)

    margin1 = cross * math.tan(math.radians(abs(a1))) + cross + extra_start
    margin2 = cross * math.tan(math.radians(abs(a2))) + cross + extra_end
    total_length = margin1 + L + margin2

    outer_curve = make_rect(W, H, R, -margin1)

    if T <= 0 or T * 2 >= min(W, H):
        ext = rg.Extrusion.Create(outer_curve, total_length, True)
        brep = ext.ToBrep() if ext else None
        solid = [brep] if brep else []
    else:
        inner_w = W - 2 * T
        inner_h = H - 2 * T
        inner_r = max(R - T, 0.0)
        inner_curve = make_rect(inner_w, inner_h, inner_r, -margin1)
        solid = build_hollow_extrusion(outer_curve, inner_curve, total_length) or []

    normal_start = rg.Vector3d(0, 0, 1)
    normal_start.Rotate(math.radians(a1), rg.Vector3d.XAxis)
    plane_start = rg.Plane(rg.Point3d(0, 0, 0), normal_start)
    normal_end = rg.Vector3d(0, 0, -1)
    normal_end.Rotate(math.radians(a2), rg.Vector3d.XAxis)
    plane_end = rg.Plane(rg.Point3d(0, 0, L), normal_end)

    cut_plane_start = rg.Plane(rg.Point3d(0, 0, 0) - normal_start * extra_start, normal_start)
    cut_plane_end = rg.Plane(rg.Point3d(0, 0, L) - normal_end * extra_end, normal_end)

    result = solid
    if result:
        step1 = rg.Brep.CreateBooleanIntersection(result, [cutting_box(cut_plane_start, cross)], 0.1)
        if step1:
            result = list(step1)
            step2 = rg.Brep.CreateBooleanIntersection(result, [cutting_box(cut_plane_end, cross)], 0.1)
            if step2:
                result = list(step2)

    return result, plane_start, -normal_start, plane_end, -normal_end


# ---------------------------------------------------------------
# фланец с болтовым кругом и раскосами — строится тем же
# безопасным способом (стенки + пробитые торцевые пластины + Join)
# ---------------------------------------------------------------

def bolt_holes_local(bcd, hole_d, count, rotation_deg=0.0):
    holes = []
    if count <= 0 or hole_d <= 0 or bcd <= 0:
        return holes
    r = bcd / 2.0
    hr = hole_d / 2.0
    start = math.pi / 2.0 + math.radians(rotation_deg)
    for i in range(count):
        ang = start + i * (2.0 * math.pi / count)
        cx = r * math.cos(ang)
        cy = r * math.sin(ang)
        plane = rg.Plane(rg.Point3d(cx, cy, 0), rg.Vector3d(0, 0, 1))
        holes.append(rg.Circle(plane, hr).ToNurbsCurve())
    return holes


def rect_bolt_holes_local(w, h, hole_d, count):
    # отверстия по углам прямоугольника; если их больше 4 — лишние равномерно
    # распределяются по сторонам между углами (углы всегда заняты первыми)
    holes = []
    if count <= 0 or hole_d <= 0:
        return holes
    hr = hole_d / 2.0
    hw = w / 2.0
    hh = h / 2.0
    corners = [(hw, hh), (-hw, hh), (-hw, -hh), (hw, -hh)]

    if count <= 4:
        pts = corners[:count]
    else:
        pts = []
        extra = count - 4
        side_len = [w, h, w, h]
        total = 2.0 * (w + h)
        extra_per_side = [int(round(extra * s / total)) for s in side_len]
        while sum(extra_per_side) < extra:
            extra_per_side[extra_per_side.index(min(extra_per_side))] += 1
        while sum(extra_per_side) > extra:
            extra_per_side[extra_per_side.index(max(extra_per_side))] -= 1
        for i in range(4):
            p0 = corners[i]
            p1 = corners[(i + 1) % 4]
            pts.append(p0)
            n = extra_per_side[i]
            for k in range(1, n + 1):
                t = float(k) / (n + 1)
                pts.append((p0[0] + (p1[0] - p0[0]) * t, p0[1] + (p1[1] - p0[1]) * t))

    for (cx, cy) in pts:
        plane = rg.Plane(rg.Point3d(cx, cy, 0), rg.Vector3d(0, 0, 1))
        holes.append(rg.Circle(plane, hr).ToNurbsCurve())
    return holes


def pipe_hole_local(shape_idx, D, H, R):
    # контур центрального отверстия фланца — повторяет наружное сечение самой трубы
    if shape_idx == 0:
        return circle_curve(D / 2.0)
    HH = D if shape_idx != 2 else H
    return make_rect(D, HH, R)


def flange_outer_shape(shape_idx, D, H, R, fd, cross):
    # наружный контур фланца — повторяет форму трубы, но крупнее на равномерный запас
    if shape_idx == 0:
        return circle_curve(fd / 2.0)
    HH = D if shape_idx != 2 else H
    margin = max(fd - cross, 0.0)
    return make_rect(D + margin, HH + margin, R)


def build_flange_plate(outer_curve, hole_curves, outward_dir, thickness, tol=0.05):
    if thickness <= 0 or outer_curve is None:
        return None
    try:
        origin = outer_curve.PointAtStart
        far_point = origin + outward_dir * thickness
        rail_line = rg.LineCurve(origin, far_point)

        pieces = []
        outer_wall = rg.Brep.CreateFromSweep(rail_line, outer_curve, True, tol)
        if not outer_wall:
            return None
        pieces += list(outer_wall)

        far_outer = outer_curve.DuplicateCurve()
        far_outer.Translate(outward_dir * thickness)

        far_holes = []
        for hc in hole_curves:
            hole_origin = hc.PointAtStart
            hole_far = hole_origin + outward_dir * thickness
            hole_rail = rg.LineCurve(hole_origin, hole_far)

            hole_wall = rg.Brep.CreateFromSweep(hole_rail, hc, True, tol)
            if hole_wall:
                pieces += list(hole_wall)
            far_hc = hc.DuplicateCurve()
            far_hc.Translate(outward_dir * thickness)
            far_holes.append(far_hc)

        near_loops = [outer_curve] + list(hole_curves)
        far_loops = [far_outer] + far_holes

        cap_near = rg.Brep.CreatePlanarBreps(near_loops, tol)
        cap_far = rg.Brep.CreatePlanarBreps(far_loops, tol)
        if cap_near:
            pieces += list(cap_near)
        if cap_far:
            pieces += list(cap_far)

        joined = rg.Brep.JoinBreps(pieces, tol)
        if not joined:
            return pieces[0] if pieces else None
        result = joined[0]
        if result.SolidOrientation == rg.BrepSolidOrientation.Inward:
            result.Flip()
        return result
    except Exception:
        return None


GUSSET_FIXED = 15.0  # неизменяемая величина: ширина шейки и высота ножек-ступенек (по чертежу)


def build_gusset_local(pipe_r, length, height, thickness, angle):
    # косынка по чертежу: вертикальная стенка у трубы, плоская шейка сверху (15),
    # диагональ до опорной "ножки" высотой 15 у фланца, горизонтальное основание
    fx = GUSSET_FIXED
    length = max(length, fx * 2.0 + 5.0)
    height = max(height, fx * 2.0 + 5.0)
    if thickness <= 0:
        return None

    rad = rg.Vector3d(math.cos(angle), math.sin(angle), 0)
    tan_vec = rg.Vector3d(-math.sin(angle), math.cos(angle), 0)

    def pt(u, v):
        # u — вдоль радиуса от поверхности трубы наружу, v — вдоль оси, вглубь трубы
        return rg.Point3d(rad.X * (pipe_r + u), rad.Y * (pipe_r + u), -v)

    p1 = pt(fx, 0.0)           # начало среза у стыка трубы с фланцем (на плоскости фланца)
    p2 = pt(0.0, fx)           # конец среза — низ вертикальной стенки (срез 15x15, фиксирован)
    p3 = pt(0.0, height)       # верх вертикальной стенки
    p4 = pt(fx, height)        # правый край шейки (плоский верх, ширина 15 — фиксирована)
    p5 = pt(length, fx)        # низ диагонали — верх опорной ножки (высота 15 — фиксирована)
    p6 = pt(length, 0.0)       # низ опорной ножки, на плоскости фланца

    offset = tan_vec * (-thickness / 2.0)
    pts = [p1 + offset, p2 + offset, p3 + offset, p4 + offset, p5 + offset, p6 + offset, p1 + offset]

    try:
        curve = rg.PolylineCurve(pts)
        return build_flange_plate(curve, [], tan_vec, thickness)
    except Exception:
        return None


def compute_flange(shape_idx, L, D, H, T, R, A1, A2, use_curve, rail, cross,
                    fd, bolt_count, hole_d, hole_rotation,
                    place_start, place_end,
                    gusset_on, gusset_count, gusset_height, gusset_thickness,
                    thickness):
    flange_parts = []
    gusset_parts = []
    if thickness <= 0 or (not place_start and not place_end):
        return flange_parts, gusset_parts

    fd = max(fd, cross + 10.0)

    outer_local = flange_outer_shape(shape_idx, D, H, R, fd, cross)

    if shape_idx == 0:
        pipe_r = D / 2.0
        bcd = fd / 2.0 + pipe_r
        max_bcd = max(fd - hole_d - 4.0, 1.0)
        bcd = min(bcd, max_bcd)
        holes_local = [pipe_hole_local(shape_idx, D, H, R)] + bolt_holes_local(bcd, hole_d, bolt_count, hole_rotation)

        gusset_outer_r = max(fd / 2.0 - 10.0, pipe_r + GUSSET_FIXED + 5.0)
        gusset_length = gusset_outer_r - pipe_r
        gusset_start_angle = (math.pi / 2.0 + math.radians(hole_rotation)
                               + (math.pi / gusset_count if gusset_count > 0 else 0.0))
        # (угол, вылет от трубы, радиус трубы в этом направлении) — по кругу
        gusset_specs = [
            (gusset_start_angle + i * (2.0 * math.pi / gusset_count), gusset_length, pipe_r)
            for i in range(gusset_count)
        ] if (gusset_on and gusset_count > 0) else []
    else:
        pipe_w = D
        pipe_h = D if shape_idx != 2 else H
        margin = max(fd - cross, 0.0)
        flange_w = pipe_w + margin
        flange_h = pipe_h + margin
        # отверстия по углам — посередине между наружным краем фланца и трубой
        mid_w = (flange_w + pipe_w) / 2.0
        mid_h = (flange_h + pipe_h) / 2.0
        holes_local = [pipe_hole_local(shape_idx, D, H, R)] + rect_bolt_holes_local(mid_w, mid_h, hole_d, bolt_count)

        # раскосы — по центру каждой плоской стороны трубы (не по углам, где отверстия)
        edge_w = max(flange_w / 2.0 - 10.0, pipe_w / 2.0 + GUSSET_FIXED + 5.0)
        edge_h = max(flange_h / 2.0 - 10.0, pipe_h / 2.0 + GUSSET_FIXED + 5.0)
        gusset_specs = []
        if gusset_on:
            gusset_specs = [
                (0.0, edge_w - pipe_w / 2.0, pipe_w / 2.0),
                (math.pi / 2.0, edge_h - pipe_h / 2.0, pipe_h / 2.0),
                (math.pi, edge_w - pipe_w / 2.0, pipe_w / 2.0),
                (3.0 * math.pi / 2.0, edge_h - pipe_h / 2.0, pipe_h / 2.0),
            ]

    try:
        if use_curve and rail:
            t0, t1 = rail.Domain.Min, rail.Domain.Max
            tan0, tan1 = rail.TangentAt(t0), rail.TangentAt(t1)
            out0, out1 = -tan0, tan1
            plane0 = rg.Plane(rail.PointAtStart, out0)
            plane1 = rg.Plane(rail.PointAtEnd, out1)
        else:
            a1 = clamp_angle(A1)
            a2 = clamp_angle(A2)
            normal_start = rg.Vector3d(0, 0, 1)
            normal_start.Rotate(math.radians(a1), rg.Vector3d.XAxis)
            out0 = -normal_start
            normal_end = rg.Vector3d(0, 0, -1)
            normal_end.Rotate(math.radians(a2), rg.Vector3d.XAxis)
            out1 = -normal_end
            plane0 = rg.Plane(rg.Point3d(0, 0, 0), out0)
            plane1 = rg.Plane(rg.Point3d(0, 0, L), out1)

        xf0 = rg.Transform.PlaneToPlane(rg.Plane.WorldXY, plane0)
        xf1 = rg.Transform.PlaneToPlane(rg.Plane.WorldXY, plane1)

        if place_start:
            o0 = outer_local.DuplicateCurve()
            o0.Transform(xf0)
            h0 = []
            for h in holes_local:
                hc = h.DuplicateCurve()
                hc.Transform(xf0)
                h0.append(hc)
            plate0 = build_flange_plate(o0, h0, out0, thickness)
            if plate0:
                flange_parts.append(plate0)

            for ang, glen, gpr in gusset_specs:
                g = build_gusset_local(gpr, glen, gusset_height, gusset_thickness, ang)
                if g:
                    g.Transform(xf0)
                    gusset_parts.append(g)

        if place_end:
            o1 = outer_local.DuplicateCurve()
            o1.Transform(xf1)
            h1 = []
            for h in holes_local:
                hc = h.DuplicateCurve()
                hc.Transform(xf1)
                h1.append(hc)
            plate1 = build_flange_plate(o1, h1, out1, thickness)
            if plate1:
                flange_parts.append(plate1)

            for ang, glen, gpr in gusset_specs:
                g = build_gusset_local(gpr, glen, gusset_height, gusset_thickness, ang)
                if g:
                    g.Transform(xf1)
                    gusset_parts.append(g)
    except Exception:
        pass

    return flange_parts, gusset_parts


# ---------------------------------------------------------------
# сборка модели (превью)
# ---------------------------------------------------------------

def compute_geometry(shape_idx, L, D, H, T, R, A1, A2, use_curve, path_id, extra_start=0.0, extra_end=0.0):
    rail = None
    if use_curve and path_id:
        rail = rs.coercecurve(path_id)

    if shape_idx == 0:
        breps, plane0, out0, plane1, out1 = build_round(L, D, T, A1, A2, use_curve, rail, extra_start, extra_end)
        cross = D
    elif shape_idx == 1:
        breps, plane0, out0, plane1, out1 = build_rect(L, D, D, T, R, A1, A2, use_curve, rail, extra_start, extra_end)
        cross = D
    else:
        breps, plane0, out0, plane1, out1 = build_rect(L, D, H, T, R, A1, A2, use_curve, rail, extra_start, extra_end)
        cross = max(D, H)

    return breps, plane0, out0, plane1, out1, cross


def rebuild(shape_idx, L, D, H, T, R, A1, A2, use_curve, path_id,
            flange_on, flange_thickness, fd, bolt_count, hole_d, hole_rotation,
            place_start, place_end,
            gusset_on, gusset_count, gusset_height, gusset_thickness):
    ensure_preview_layers()
    clear_preview_layers()

    rail = None
    if use_curve and path_id:
        rail = rs.coercecurve(path_id)

    extra_start = flange_thickness / 2.0 if (flange_on and place_start) else 0.0
    extra_end = flange_thickness / 2.0 if (flange_on and place_end) else 0.0

    breps, plane0, out0, plane1, out1, cross = compute_geometry(
        shape_idx, L, D, H, T, R, A1, A2, use_curve, path_id, extra_start, extra_end
    )

    pipe_ids = []
    if breps:
        for b in breps:
            if b:
                gid = sc.doc.Objects.AddBrep(b)
                pipe_ids.append(gid)
    if pipe_ids:
        rs.ObjectLayer(pipe_ids, LAYER_PIPE)

    if flange_on:
        flange_breps, gusset_breps = compute_flange(
            shape_idx, L, D, H, T, R, A1, A2, use_curve, rail, cross,
            fd, bolt_count, hole_d, hole_rotation,
            place_start, place_end,
            gusset_on, gusset_count, gusset_height, gusset_thickness,
            flange_thickness
        )
        flange_ids = [sc.doc.Objects.AddBrep(fb) for fb in flange_breps]
        if flange_ids:
            rs.ObjectLayer(flange_ids, LAYER_FLANGE)

        gusset_ids = [sc.doc.Objects.AddBrep(gb) for gb in gusset_breps]
        if gusset_ids:
            rs.ObjectLayer(gusset_ids, LAYER_GUSSET)

    sc.doc.Views.Redraw()


# ---------------------------------------------------------------
# имя слоя и финализация (кнопка "Готово")
# ---------------------------------------------------------------

def format_dimensions(shape_idx, D, H, T):
    d = int(round(D))
    h = int(round(H))
    t = T if T == int(T) else round(T, 1)
    t_str = str(int(t)) if float(t) == int(t) else str(t)

    if shape_idx == 0:
        return u"{0}x{1}".format(d, t_str)
    elif shape_idx == 1:
        return u"{0}x{0}x{1}".format(d, t_str)
    else:
        return u"{0}x{1}x{2}".format(d, h, t_str)


def format_sheet_thickness(t):
    t_str = str(int(t)) if float(t) == int(t) else str(round(t, 1))
    return u"Лист {0}мм".format(t_str)


def finalize_to_named_layer(shape_idx, L, D, H, T, R, A1, A2, use_curve, path_id, show_h,
                             flange_on, flange_thickness, fd, bolt_count, hole_d, hole_rotation,
                             place_start, place_end,
                             gusset_on, gusset_count, gusset_height, gusset_thickness):
    dims = format_dimensions(shape_idx, D, H, T)

    if show_h:
        pipe_layer = u"Труба Н {0}".format(dims)
    else:
        pipe_layer = u"Труба {0}".format(dims)

    if not rs.IsLayer(pipe_layer):
        rs.AddLayer(pipe_layer, (0, 0, 0))

    rail = None
    if use_curve and path_id:
        rail = rs.coercecurve(path_id)

    extra_start = flange_thickness / 2.0 if (flange_on and place_start) else 0.0
    extra_end = flange_thickness / 2.0 if (flange_on and place_end) else 0.0

    breps, plane0, out0, plane1, out1, cross = compute_geometry(
        shape_idx, L, D, H, T, R, A1, A2, use_curve, path_id, extra_start, extra_end
    )

    total = 0

    pipe_ids = [sc.doc.Objects.AddBrep(b) for b in breps if b]
    if pipe_ids:
        rs.ObjectLayer(pipe_ids, pipe_layer)
        total += len(pipe_ids)

    if flange_on:
        flange_breps, gusset_breps = compute_flange(
            shape_idx, L, D, H, T, R, A1, A2, use_curve, rail, cross,
            fd, bolt_count, hole_d, hole_rotation,
            place_start, place_end,
            gusset_on, gusset_count, gusset_height, gusset_thickness,
            flange_thickness
        )

        if flange_breps:
            flange_layer = format_sheet_thickness(flange_thickness)
            if not rs.IsLayer(flange_layer):
                rs.AddLayer(flange_layer, (150, 150, 150))
            flange_ids = [sc.doc.Objects.AddBrep(fb) for fb in flange_breps if fb]
            if flange_ids:
                rs.ObjectLayer(flange_ids, flange_layer)
                total += len(flange_ids)

        if gusset_breps:
            gusset_layer = format_sheet_thickness(gusset_thickness)
            if not rs.IsLayer(gusset_layer):
                rs.AddLayer(gusset_layer, (150, 150, 150))
            gusset_ids = [sc.doc.Objects.AddBrep(gb) for gb in gusset_breps if gb]
            if gusset_ids:
                rs.ObjectLayer(gusset_ids, gusset_layer)
                total += len(gusset_ids)

    sc.doc.Views.Redraw()
    return pipe_layer, total


class PipeConfiguratorForm(forms.Form):
    def __init__(self):
        self.Title = u"Pipe Configurator"
        self.Padding = drawing.Padding(14)
        self.Resizable = True
        self.ClientSize = drawing.Size(380, 820)

        self.path_id = None

        self.shape_combo = forms.DropDown()
        self.shape_combo.Items.Add(u"Круглая")
        self.shape_combo.Items.Add(u"Квадратная")
        self.shape_combo.Items.Add(u"Прямоугольная")
        self.shape_combo.SelectedIndex = 0
        self.shape_combo.SelectedIndexChanged += self.on_shape_changed

        self.preset_filter = forms.TextBox()
        self.preset_filter.PlaceholderText = u"Поиск размера… например 50 или Ду25"
        self.preset_filter.TextChanged += self.on_preset_filter_changed

        self.preset_combo = forms.DropDown()
        self.preset_combo.SelectedIndexChanged += self.on_preset_selected
        self._preset_data = []

        self.slider_L, self.step_L, self.row_L = self.slider_field(100, 12000, 1000)
        self.slider_D, self.step_D, self.row_D = self.slider_field(10, 300, 89)
        self.slider_H, self.step_H, self.row_H_ctrl = self.slider_field(10, 300, 40)
        self.slider_T, self.step_T, self.row_T = self.slider_field(0, 40, 5, decimals=1, step=0.5)
        self.slider_R, self.step_R, self.row_R_ctrl = self.slider_field(0, 60, 4)
        self.slider_A1, self.step_A1, self.row_A1 = self.slider_field(-60, 60, 0)
        self.slider_A2, self.step_A2, self.row_A2 = self.slider_field(-60, 60, 0)

        self.flange_check = forms.CheckBox(Text=u"Фланец на торцах (болтовой круг)")
        self.flange_check.CheckedChanged += self.on_change

        self.flange_preset_combo = forms.DropDown()
        self.flange_preset_combo.Items.Add(u"— свой размер —")
        for row in FLANGE_PRESETS:
            self.flange_preset_combo.Items.Add(row[0])
        self.flange_preset_combo.SelectedIndex = 0
        self.flange_preset_combo.SelectedIndexChanged += self.on_flange_preset_selected

        self.slider_FD, self.step_FD, self.row_FD = self.slider_field(20, 800, 150)
        self.slider_FT, self.step_FT, self.row_FT = self.slider_field(1, 50, 8)
        self.slider_BC, self.step_BC, self.row_BC = self.slider_field(2, 24, 4)
        self.slider_HD, self.step_HD, self.row_HD = self.slider_field(1, 50, 9, decimals=1, step=0.5)
        self.slider_HR, self.step_HR, self.row_HR = self.slider_field(0, 360, 0)

        self.place_start_check = forms.CheckBox(Text=u"В начале")
        self.place_start_check.Checked = True
        self.place_start_check.CheckedChanged += self.on_change
        self.place_end_check = forms.CheckBox(Text=u"В конце")
        self.place_end_check.Checked = True
        self.place_end_check.CheckedChanged += self.on_change

        self.gusset_check = forms.CheckBox(Text=u"Раскосы (рёбра жёсткости)")
        self.gusset_check.CheckedChanged += self.on_change
        self.slider_GC, self.step_GC, self.row_GC = self.slider_field(2, 16, 4)
        self.slider_GH, self.step_GH, self.row_GH = self.slider_field(5, 300, 40)
        self.slider_GT, self.step_GT, self.row_GT = self.slider_field(1, 30, 5)

        self.curve_check = forms.CheckBox(Text=u"Труба по кривой (вместо прямой)")
        self.curve_check.CheckedChanged += self.on_curve_toggle

        self.path_button = forms.Button(Text=u"Выбрать кривую в Rhino…")
        self.path_button.Click += self.on_pick_curve
        self.path_button.Enabled = False
        self.path_label = forms.Label(Text=u"Кривая не выбрана")

        self.h_check = forms.CheckBox(Text=u'Показывать "Н" (отдельная позиция) в имени слоя')
        self.h_check.Checked = False

        self.done_button = forms.Button(Text=u"Создать")
        self.done_button.Click += self.on_done
        self.done_label = forms.Label(Text=u"")

        # --- секция: профиль ---
        grp_shape = forms.GroupBox(Text=u"Профиль")
        lay_shape = forms.DynamicLayout()
        lay_shape.Padding = drawing.Padding(8)
        lay_shape.Spacing = drawing.Size(4, 6)
        lay_shape.AddRow(self.shape_combo)
        grp_shape.Content = lay_shape

        # --- секция: размеры ---
        grp_size = forms.GroupBox(Text=u"Размеры, мм")
        lay_size = forms.DynamicLayout()
        lay_size.Padding = drawing.Padding(8)
        lay_size.Spacing = drawing.Size(4, 5)
        lay_size.AddRow(self.preset_filter)
        lay_size.AddRow(self.preset_combo)
        lay_size.AddRow(self.labeled_row(u"L", self.row_L))
        lay_size.AddRow(self.labeled_row(u"D", self.row_D))
        self.block_H = self.labeled_row(u"H", self.row_H_ctrl)
        lay_size.AddRow(self.block_H)
        lay_size.AddRow(self.labeled_row(u"T", self.row_T))
        self.block_R = self.labeled_row(u"R", self.row_R_ctrl)
        lay_size.AddRow(self.block_R)
        grp_size.Content = lay_size

        # --- секция: срез торцов ---
        grp_cut = forms.GroupBox(Text=u"Срез торцов, °")
        lay_cut = forms.DynamicLayout()
        lay_cut.Padding = drawing.Padding(8)
        lay_cut.Spacing = drawing.Size(4, 5)
        self.block_A1 = self.labeled_row(u"A1", self.row_A1)
        lay_cut.AddRow(self.block_A1)
        self.block_A2 = self.labeled_row(u"A2", self.row_A2)
        lay_cut.AddRow(self.block_A2)
        grp_cut.Content = lay_cut
        self.grp_cut = grp_cut

        # --- секция: фланец ---
        grp_flange = forms.GroupBox(Text=u"Фланец")
        lay_flange = forms.DynamicLayout()
        lay_flange.Padding = drawing.Padding(8)
        lay_flange.Spacing = drawing.Size(4, 6)
        lay_flange.AddRow(self.flange_check)
        lay_flange.AddRow(self.flange_preset_combo)

        row_ends = forms.StackLayout()
        row_ends.Orientation = forms.Orientation.Horizontal
        row_ends.Spacing = 16
        row_ends.Items.Add(self.place_start_check)
        row_ends.Items.Add(self.place_end_check)
        self.block_ends = row_ends
        lay_flange.AddRow(self.block_ends)

        self.block_FD = self.labeled_row(u"Диам.", self.row_FD)
        lay_flange.AddRow(self.block_FD)
        self.block_FT = self.labeled_row(u"Толщ.", self.row_FT)
        lay_flange.AddRow(self.block_FT)
        self.block_BC = self.labeled_row(u"Кол-во", self.row_BC)
        lay_flange.AddRow(self.block_BC)
        self.block_HD = self.labeled_row(u"Отв.", self.row_HD)
        lay_flange.AddRow(self.block_HD)
        self.block_HR = self.labeled_row(u"Угол", self.row_HR)
        lay_flange.AddRow(self.block_HR)
        lay_flange.AddRow(forms.Label(Text=u"Окружность отверстий — по центру между краем и трубой"))

        lay_flange.AddRow(forms.Label(Text=u"—"))
        lay_flange.AddRow(self.gusset_check)
        self.block_GC = self.labeled_row(u"Кол-во", self.row_GC)
        lay_flange.AddRow(self.block_GC)
        self.block_GH = self.labeled_row(u"Высота", self.row_GH)
        lay_flange.AddRow(self.block_GH)
        self.block_GT = self.labeled_row(u"Толщ.", self.row_GT)
        lay_flange.AddRow(self.block_GT)
        self.block_G_note = forms.Label(Text=u"Длина — по стандарту, на 10мм короче края фланца")
        lay_flange.AddRow(self.block_G_note)

        grp_flange.Content = lay_flange

        # --- секция: путь по кривой ---
        grp_curve = forms.GroupBox(Text=u"Путь")
        lay_curve = forms.DynamicLayout()
        lay_curve.Padding = drawing.Padding(8)
        lay_curve.Spacing = drawing.Size(4, 6)
        lay_curve.AddRow(self.curve_check)
        lay_curve.AddRow(self.path_button)
        lay_curve.AddRow(self.path_label)
        grp_curve.Content = lay_curve

        # --- секция: сохранение ---
        grp_save = forms.GroupBox(Text=u"Сохранение")
        lay_save = forms.DynamicLayout()
        lay_save.Padding = drawing.Padding(8)
        lay_save.Spacing = drawing.Size(4, 6)
        lay_save.AddRow(self.h_check)
        lay_save.AddRow(self.done_button)
        lay_save.AddRow(self.done_label)
        grp_save.Content = lay_save

        layout = forms.DynamicLayout()
        layout.Spacing = drawing.Size(0, 10)
        layout.AddRow(grp_shape)
        layout.AddRow(grp_size)
        layout.AddRow(grp_cut)
        layout.AddRow(grp_flange)
        layout.AddRow(grp_curve)
        layout.AddRow(grp_save)

        self.Content = forms.Scrollable(Content=layout)
        self.refresh_presets()
        self.on_change(None, None)

    def slider_field(self, mn, mx, val, decimals=0, step=None):
        scale = 10 ** decimals
        if step is None:
            step = (1.0 / scale) if decimals > 0 else 1

        slider = forms.Slider()
        slider.MinValue = int(round(mn * scale))
        slider.MaxValue = int(round(mx * scale))
        slider.Value = int(round(val * scale))

        stepper = forms.NumericStepper()
        stepper.MinValue = mn
        stepper.MaxValue = mx
        stepper.DecimalPlaces = decimals
        stepper.Increment = step
        stepper.Value = val
        stepper.Width = 68

        guard = {"on": False}

        def slider_changed(sender, e):
            if guard["on"]:
                return
            guard["on"] = True
            stepper.Value = slider.Value / float(scale)
            guard["on"] = False
            self.on_change(sender, e)

        def stepper_value_changed(sender, e):
            if guard["on"]:
                return
            guard["on"] = True
            v = max(mn, min(mx, stepper.Value))
            slider.Value = int(round(v * scale))
            guard["on"] = False

        def commit(sender, e):
            self.on_change(sender, e)

        def key_down(sender, e):
            if e.Key == forms.Keys.Enter:
                commit(sender, e)

        slider.ValueChanged += slider_changed
        stepper.ValueChanged += stepper_value_changed
        stepper.LostFocus += commit
        stepper.KeyDown += key_down

        row = forms.StackLayout()
        row.Orientation = forms.Orientation.Horizontal
        row.Spacing = 8
        row.VerticalContentAlignment = forms.VerticalAlignment.Center
        row.Items.Add(forms.StackLayoutItem(slider, forms.VerticalAlignment.Center, True))
        row.Items.Add(stepper)

        return slider, stepper, row

    def labeled_row(self, short_text, control_row):
        lbl = forms.Label(Text=short_text)
        lbl.Width = 26
        row = forms.StackLayout()
        row.Orientation = forms.Orientation.Horizontal
        row.Spacing = 6
        row.VerticalContentAlignment = forms.VerticalAlignment.Center
        row.Items.Add(forms.StackLayoutItem(lbl, forms.VerticalAlignment.Center))
        row.Items.Add(forms.StackLayoutItem(control_row, forms.VerticalAlignment.Center, True))
        return row

    def on_shape_changed(self, sender, e):
        self.preset_filter.Text = u""
        self.refresh_presets()
        self.on_change(sender, e)

    def on_preset_filter_changed(self, sender, e):
        self.refresh_presets()

    def refresh_presets(self):
        self.preset_combo.SelectedIndexChanged -= self.on_preset_selected
        self.preset_combo.Items.Clear()
        self.preset_combo.Items.Add(u"— свой размер —")

        shape_idx = self.shape_combo.SelectedIndex
        if shape_idx == 0:
            full_data = ROUND_PRESETS
        elif shape_idx == 1:
            full_data = SQUARE_PRESETS
        else:
            full_data = RECT_PRESETS

        query = (self.preset_filter.Text or u"").strip().lower()
        if query:
            data = [row for row in full_data if query in row[0].lower()]
        else:
            data = full_data
        self._preset_data = data

        for row in data:
            self.preset_combo.Items.Add(row[0])

        self.preset_combo.SelectedIndex = 0
        self.preset_combo.SelectedIndexChanged += self.on_preset_selected

    def on_preset_selected(self, sender, e):
        idx = self.preset_combo.SelectedIndex
        if idx <= 0:
            return
        row = self._preset_data[idx - 1]
        shape_idx = self.shape_combo.SelectedIndex

        if shape_idx == 2:
            _, w, h, t = row
            self.step_D.Value = w
            self.step_H.Value = h
            self.step_T.Value = t
        else:
            _, d, t = row
            self.step_D.Value = d
            self.step_T.Value = t

        self.on_change(sender, e)

    def on_flange_preset_selected(self, sender, e):
        idx = self.flange_preset_combo.SelectedIndex
        if idx <= 0:
            return
        row = FLANGE_PRESETS[idx - 1]
        _, d, db, dh, n, b = row
        self.step_FD.Value = d
        self.step_HD.Value = dh
        self.step_BC.Value = n
        self.step_FT.Value = b
        self.flange_check.Checked = True
        self.on_change(sender, e)

    def on_pick_curve(self, sender, e):
        self.Visible = False
        obj_id = rs.GetObject(u"Выберите кривую для пути трубы", rs.filter.curve)
        self.Visible = True
        if obj_id:
            self.path_id = obj_id
            self.path_label.Text = u"Кривая выбрана ✓"
        else:
            self.path_label.Text = u"Кривая не выбрана"
        self.on_change(None, None)

    def on_curve_toggle(self, sender, e):
        use_curve = self.curve_check.Checked
        self.path_button.Enabled = use_curve
        self.slider_L.Enabled = not use_curve
        self.step_L.Enabled = not use_curve
        self.slider_A1.Enabled = not use_curve
        self.step_A1.Enabled = not use_curve
        self.slider_A2.Enabled = not use_curve
        self.step_A2.Enabled = not use_curve
        self.on_change(sender, e)

    def on_done(self, sender, e):
        self.apply_done()

    def apply_done(self):
        shape_idx = self.shape_combo.SelectedIndex
        D = self.step_D.Value
        H = self.step_H.Value if shape_idx == 2 else D
        name, count = finalize_to_named_layer(
            shape_idx,
            self.step_L.Value, D, H,
            self.step_T.Value, self.step_R.Value,
            self.step_A1.Value, self.step_A2.Value,
            self.curve_check.Checked, self.path_id,
            self.h_check.Checked,
            self.flange_check.Checked, self.step_FT.Value, self.step_FD.Value,
            int(self.step_BC.Value), self.step_HD.Value, self.step_HR.Value,
            self.place_start_check.Checked, self.place_end_check.Checked,
            self.gusset_check.Checked, int(self.step_GC.Value),
            self.step_GH.Value, self.step_GT.Value
        )
        self.done_label.Text = u"Создано на слое: {0} ({1} об.)".format(name, count)

    def on_change(self, sender, e):
        self.apply_update()

    def apply_update(self):
        shape_idx = self.shape_combo.SelectedIndex
        self.block_H.Visible = (shape_idx == 2)
        self.block_R.Visible = (shape_idx in (1, 2))

        use_curve = self.curve_check.Checked
        self.block_A1.Visible = not use_curve
        self.block_A2.Visible = not use_curve

        is_round = (shape_idx == 0)

        flange_on = self.flange_check.Checked
        self.block_ends.Visible = flange_on
        self.block_FD.Visible = flange_on
        self.block_FT.Visible = flange_on
        self.block_BC.Visible = flange_on
        self.block_HD.Visible = flange_on
        self.block_HR.Visible = flange_on and is_round

        gusset_on = self.gusset_check.Checked
        self.gusset_check.Visible = flange_on
        self.block_GC.Visible = flange_on and gusset_on and is_round
        self.block_GH.Visible = flange_on and gusset_on
        self.block_GT.Visible = flange_on and gusset_on
        self.block_G_note.Visible = flange_on and gusset_on

        self.done_label.Text = u""

        rebuild(
            shape_idx,
            self.step_L.Value, self.step_D.Value, self.step_H.Value,
            self.step_T.Value, self.step_R.Value,
            self.step_A1.Value, self.step_A2.Value,
            use_curve, self.path_id,
            flange_on, self.step_FT.Value, self.step_FD.Value,
            int(self.step_BC.Value), self.step_HD.Value, self.step_HR.Value,
            self.place_start_check.Checked, self.place_end_check.Checked,
            gusset_on, int(self.step_GC.Value),
            self.step_GH.Value, self.step_GT.Value
        )


form = PipeConfiguratorForm()
form.Owner = Rhino.UI.RhinoEtoApp.MainWindow
form.Show()