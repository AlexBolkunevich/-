# -*- coding: utf-8 -*-
"""
MatePlane.py - Rhino 8

Сопряжение (mate) по плоскости:
  1) выбираете плоскую грань объекта, который нужно ПЕРЕМЕСТИТЬ
  2) выбираете плоскую грань НЕПОДВИЖНОГО объекта (цель)
  скрипт перемещает/поворачивает первый объект так,
  чтобы его выбранная плоскость совпала с плоскостью цели.

Запуск в Rhino:
    _-RunPythonScript "полный_путь\MatePlane.py"

Можно повесить на алиас или кнопку панели инструментов.
"""

import rhinoscriptsyntax as rs
import Rhino
import scriptcontext as sc
import Rhino.Input.Custom as ric
import Rhino.Geometry as rg
import math


def pick_planar_face(prompt):
    """Просит выбрать грань, возвращает (object_id, Plane) в точке пика,
    с нормалью, направленной наружу тела (с учётом OrientationIsReversed)."""
    rs.UnselectAllObjects()

    go = ric.GetObject()
    go.SetCommandPrompt(prompt)
    go.GeometryFilter = Rhino.DocObjects.ObjectType.Surface
    go.SubObjectSelect = True
    go.DeselectAllBeforePostSelect = True
    # запрещаем использовать уже имеющееся (старое) выделение -
    # заставляем пользователя кликнуть заново
    go.EnablePreSelect(False, True)

    result = go.Get()
    if result != Rhino.Input.GetResult.Object:
        return None, None

    objref = go.Object(0)
    face = objref.Face()
    if face is None:
        print("Выбранный объект не является гранью/поверхностью.")
        return None, None

    if not face.IsPlanar(0.001):
        print("Внимание: выбранная грань не плоская, будет использована "
              "касательная плоскость в точке выбора.")

    pt = objref.SelectionPoint()
    if pt is not None and pt.IsValid:
        ok, u, v = face.ClosestPoint(pt)
        if not ok:
            u = face.Domain(0).Mid
            v = face.Domain(1).Mid
    else:
        u = face.Domain(0).Mid
        v = face.Domain(1).Mid

    ok, plane = face.FrameAt(u, v)
    if not ok:
        print("Не удалось построить плоскость грани.")
        return None, None

    # Развернуть нормаль наружу тела, если поверхность инвертирована
    if face.OrientationIsReversed:
        plane = rg.Plane(plane.Origin, plane.YAxis, plane.XAxis)

    return objref.ObjectId, plane


def build_translate_only(move_plane, target_plane):
    """Сдвиг строго вдоль нормали перемещаемой грани (одна ось, без
    поворота), пока плоскость не совпадёт с целевой. None, если ось
    скольжения лежит в целевой плоскости (решения нет)."""

    move_normal = rg.Vector3d(move_plane.ZAxis)
    move_normal.Unitize()
    target_normal = rg.Vector3d(target_plane.ZAxis)
    target_normal.Unitize()

    denom = move_normal * target_normal
    if abs(denom) < 1e-6:
        return None

    numer = (target_plane.Origin - move_plane.Origin) * target_normal
    t = numer / denom

    return rg.Transform.Translation(move_normal * t)


def build_parallel_transform(move_plane, target_plane):
    """Режим "Совпадают": если грани ещё не параллельны - доворачивает
    объект вокруг выбранной точки МИНИМАЛЬНО возможным углом (направление
    нормали цели при этом не важно - плоскости параллельны что при
    совпадающих, что при противоположных нормалях, так что берём тот
    вариант, который требует меньшего поворота, чтобы деталь не
    "переворачивало"), а затем сдвигает объект вдоль (уже параллельной)
    нормали по одной оси, пока плоскости не совпадут."""

    move_normal = rg.Vector3d(move_plane.ZAxis)
    move_normal.Unitize()
    target_normal = rg.Vector3d(target_plane.ZAxis)
    target_normal.Unitize()

    # выбираем ближайшее направление цели (само или развёрнутое на 180°),
    # чтобы доворот был минимальным
    angle_pos = rg.Vector3d.VectorAngle(move_normal, target_normal)
    if angle_pos > math.pi / 2.0:
        target_normal = -target_normal
        angle = math.pi - angle_pos
    else:
        angle = angle_pos

    if angle < 1e-9:
        R = rg.Transform.Identity
    elif math.pi - angle < 1e-9:
        axis = rg.Vector3d(move_plane.XAxis)
        R = rg.Transform.Rotation(math.pi, axis, move_plane.Origin)
    else:
        axis = rg.Vector3d.CrossProduct(move_normal, target_normal)
        axis.Unitize()
        R = rg.Transform.Rotation(angle, axis, move_plane.Origin)

    rotated_plane = rg.Plane(move_plane)
    rotated_plane.Transform(R)

    T = build_translate_only(rotated_plane, target_plane)
    if T is None:
        T = rg.Transform.Identity

    return T * R


def build_two_plane_mate(moveA1, targetB1, moveA2, targetB2, flip):
    """Совмещает ОДНИМ поворотом сразу две пары плоскостей:
    (moveA1 -> targetB1) и (moveA2 -> targetB2).

    Поворот строится через ортонормированные базисы (Грам-Шмидт) обеих
    пар нормалей - первая пара совмещается точно, вторая максимально
    точно (если исходная геометрия объектов не идеально согласована -
    появится небольшая остаточная невязка, но без "переворотов").

    После поворота считается сдвиг (замкнутая формула, минимальной
    длины), который ставит обе выбранные точки РОВНО на свои целевые
    плоскости одновременно.

    Возвращает (xform, None) или (None, "текст ошибки")."""

    n1a = rg.Vector3d(moveA1.ZAxis); n1a.Unitize()
    n2a = rg.Vector3d(moveA2.ZAxis); n2a.Unitize()
    n1b = rg.Vector3d(targetB1.ZAxis); n1b.Unitize()
    n2b = rg.Vector3d(targetB2.ZAxis); n2b.Unitize()

    if flip:
        n1b = -n1b
        n2b = -n2b

    # ортонормированный базис источника
    e1 = rg.Vector3d(n1a)
    e2 = n2a - e1 * (e1 * n2a)
    if e2.Length < 1e-6:
        return None, "Две выбранные плоскости на ПЕРЕМЕЩАЕМОМ объекте параллельны друг другу - выберите другую пару граней."
    e2.Unitize()
    e3 = rg.Vector3d.CrossProduct(e1, e2)

    # ортонормированный базис цели
    f1 = rg.Vector3d(n1b)
    f2 = n2b - f1 * (f1 * n2b)
    if f2.Length < 1e-6:
        return None, "Две выбранные плоскости на ЦЕЛЕВОМ объекте параллельны друг другу - выберите другую пару граней."
    f2.Unitize()
    f3 = rg.Vector3d.CrossProduct(f1, f2)

    # R * e_i = f_i  =>  R = sum_k f_k * e_k^T
    R = rg.Transform.Identity
    R.M00 = f1.X * e1.X + f2.X * e2.X + f3.X * e3.X
    R.M01 = f1.X * e1.Y + f2.X * e2.Y + f3.X * e3.Y
    R.M02 = f1.X * e1.Z + f2.X * e2.Z + f3.X * e3.Z
    R.M10 = f1.Y * e1.X + f2.Y * e2.X + f3.Y * e3.X
    R.M11 = f1.Y * e1.Y + f2.Y * e2.Y + f3.Y * e3.Y
    R.M12 = f1.Y * e1.Z + f2.Y * e2.Z + f3.Y * e3.Z
    R.M20 = f1.Z * e1.X + f2.Z * e2.X + f3.Z * e3.X
    R.M21 = f1.Z * e1.Y + f2.Z * e2.Y + f3.Z * e3.Y
    R.M22 = f1.Z * e1.Z + f2.Z * e2.Z + f3.Z * e3.Z

    p1_rot = rg.Point3d(moveA1.Origin); p1_rot.Transform(R)
    p2_rot = rg.Point3d(moveA2.Origin); p2_rot.Transform(R)

    d1 = (targetB1.Origin - p1_rot) * n1b
    d2 = (targetB2.Origin - p2_rot) * n2b

    A12 = n1b * n2b
    det = 1.0 - A12 * A12
    if abs(det) < 1e-9:
        return None, "Целевые плоскости почти параллельны друг другу - сдвиг однозначно не считается."

    a = (d1 - A12 * d2) / det
    b = (d2 - A12 * d1) / det
    t = n1b * a + n2b * b

    T = rg.Transform.Translation(t)
    return T * R, None


def pick_axis_feature(prompt):
    """Выбор оси отверстия: кликнуть можно ЦИЛИНДРИЧЕСКУЮ/КОНИЧЕСКУЮ
    грань отверстия ИЛИ его круглую кромку. Возвращает (obj_id, точка на
    оси, направление оси) или (None, None, None)."""
    rs.UnselectAllObjects()

    go = ric.GetObject()
    go.SetCommandPrompt(prompt)
    go.GeometryFilter = Rhino.DocObjects.ObjectType.Surface | Rhino.DocObjects.ObjectType.Curve
    go.SubObjectSelect = True
    go.DeselectAllBeforePostSelect = True
    go.EnablePreSelect(False, True)

    result = go.Get()
    if result != Rhino.Input.GetResult.Object:
        return None, None, None

    objref = go.Object(0)
    obj_id = objref.ObjectId

    face = objref.Face()
    if face is not None:
        surf = face.UnderlyingSurface()
        cyl_ok, cyl = surf.TryGetCylinder()
        if cyl_ok:
            axis_pt = cyl.Center
            axis_dir = cyl.Axis
            axis_dir.Unitize()
            return obj_id, axis_pt, axis_dir
        cone_ok, cone = surf.TryGetCone()
        if cone_ok:
            axis_pt = cone.ApexPoint
            axis_dir = cone.Axis
            axis_dir.Unitize()
            return obj_id, axis_pt, axis_dir
        print("Грань не цилиндрическая/коническая - попробуйте кликнуть "
              "круглую кромку отверстия.")
        return None, None, None

    curve = objref.Curve()
    if curve is not None:
        circ_ok, circle = curve.TryGetCircle(0.001)
        if circ_ok:
            axis_pt = circle.Center
            axis_dir = circle.Normal
            axis_dir.Unitize()
            return obj_id, axis_pt, axis_dir
        print("Выбранная кромка не окружность - не удалось определить ось отверстия.")
        return None, None, None

    print("Нужно выбрать цилиндрическую грань или круглую кромку отверстия.")
    return None, None, None


def build_axis_mate(move_pt, move_dir, target_pt, target_dir):
    """Соосность: доворот направления оси МИНИМАЛЬНЫМ углом (как в режиме
    "Совпадают" для плоскостей - направление стрелки оси неважно, отверстие
    симметрично), вокруг выбранной точки, затем сдвиг ПЕРПЕНДИКУЛЯРНО оси,
    чтобы линии совпали. Скольжение вдоль оси остаётся свободным."""

    move_dir = rg.Vector3d(move_dir); move_dir.Unitize()
    target_dir = rg.Vector3d(target_dir); target_dir.Unitize()

    angle_pos = rg.Vector3d.VectorAngle(move_dir, target_dir)
    if angle_pos > math.pi / 2.0:
        target_dir = -target_dir
        angle = math.pi - angle_pos
    else:
        angle = angle_pos

    if angle < 1e-9:
        R = rg.Transform.Identity
    elif math.pi - angle < 1e-9:
        arbitrary = rg.Vector3d(1, 0, 0)
        if abs(move_dir * arbitrary) > 0.9:
            arbitrary = rg.Vector3d(0, 1, 0)
        axis = rg.Vector3d.CrossProduct(move_dir, arbitrary)
        axis.Unitize()
        R = rg.Transform.Rotation(math.pi, axis, move_pt)
    else:
        axis = rg.Vector3d.CrossProduct(move_dir, target_dir)
        axis.Unitize()
        R = rg.Transform.Rotation(angle, axis, move_pt)

    p_rot = rg.Point3d(move_pt)
    p_rot.Transform(R)

    w = p_rot - target_pt
    along = w * target_dir
    perp = w - target_dir * along

    T = rg.Transform.Translation(-perp)

    return T * R


def get_ids_to_transform(obj_id):
    """Если объект состоит в группе(ах) - возвращает id всех объектов
    этих групп (включая сам объект), иначе - только сам объект."""
    ids = set()
    ids.add(str(obj_id))
    id_map = {str(obj_id): obj_id}

    groups = rs.ObjectGroups(obj_id)
    if groups:
        for g in groups:
            members = rs.ObjectsByGroup(g)
            if members:
                for m in members:
                    ids.add(str(m))
                    id_map[str(m)] = m

    return [id_map[k] for k in ids]


def transform_with_group(obj_id, xform):
    """Применяет трансформацию к объекту и, если он в группе, ко всем
    остальным объектам этой же группы (та же трансформация ко всем)."""
    ids = get_ids_to_transform(obj_id)
    all_ok = True
    for oid in ids:
        if not sc.doc.Objects.Transform(oid, xform, True):
            all_ok = False
    if len(ids) > 1:
        print("Вместе с объектом перемещена группа (%d объект(ов))." % len(ids))
    return all_ok


def main():
    choice = rs.ListBox(
        ["По одной плоскости", "По двум плоскостям сразу", "По соосности (отверстия)"],
        "Выберите режим сопряжения",
        "Режим сопряжения"
    )
    if choice is None:
        return

    if choice == "По двум плоскостям сразу":
        main_two_plane()
    elif choice == "По соосности (отверстия)":
        main_axis_mate()
    else:
        main_single_plane()


def main_axis_mate():
    move_id, move_pt, move_dir = pick_axis_feature(
        "Выберите ОТВЕРСТИЕ (цилиндрическую грань или круглую кромку) "
        "на ПЕРЕМЕЩАЕМОМ объекте")
    if not move_id:
        print("Отменено: ось не выбрана.")
        return

    target_id, target_pt, target_dir = pick_axis_feature(
        "Выберите ОТВЕРСТИЕ (цилиндрическую грань или круглую кромку) "
        "на НЕПОДВИЖНОМ объекте")
    if not target_id:
        print("Отменено: ось не выбрана.")
        return

    xform = build_axis_mate(move_pt, move_dir, target_pt, target_dir)

    ok = transform_with_group(move_id, xform)
    if not ok:
        print("Не удалось выполнить трансформацию.")
        return

    sc.doc.Views.Redraw()
    print("Сопряжение по соосности выполнено.")


def main_single_plane():
    move_id, move_plane = pick_planar_face(
        "Выберите ПЛОСКУЮ ГРАНЬ объекта, который нужно ПЕРЕМЕСТИТЬ")
    if not move_id:
        print("Отменено: грань не выбрана.")
        return

    target_id, target_plane = pick_planar_face(
        "Выберите ПЛОСКУЮ ГРАНЬ неподвижного объекта (цель)")
    if not target_id:
        print("Отменено: грань не выбрана.")
        return

    # Совпадают: при необходимости доворот граней до параллельности,
    # затем сдвиг вдоль (уже параллельной) нормали по одной оси
    xform = build_parallel_transform(move_plane, target_plane)

    ok = transform_with_group(move_id, xform)
    if not ok:
        print("Не удалось выполнить трансформацию.")
        return

    sc.doc.Views.Redraw()
    print("Сопряжение по плоскости выполнено.")


def main_two_plane():
    move_id1, move_plane1 = pick_planar_face(
        "1/4: ПЕРВАЯ грань ПЕРЕМЕЩАЕМОГО объекта")
    if not move_id1:
        print("Отменено: грань не выбрана.")
        return

    target_id1, target_plane1 = pick_planar_face(
        "2/4: ПЕРВАЯ целевая грань (неподвижный объект)")
    if not target_id1:
        print("Отменено: грань не выбрана.")
        return

    move_id2, move_plane2 = pick_planar_face(
        "3/4: ВТОРАЯ грань ПЕРЕМЕЩАЕМОГО объекта (тот же объект, что и в шаге 1)")
    if not move_id2:
        print("Отменено: грань не выбрана.")
        return

    if str(move_id2) != str(move_id1):
        print("Внимание: вторая грань выбрана на другом объекте, а не на "
              "перемещаемом. Двигаться будет объект из шага 1.")

    target_id2, target_plane2 = pick_planar_face(
        "4/4: ВТОРАЯ целевая грань (неподвижный объект)")
    if not target_id2:
        print("Отменено: грань не выбрана.")
        return

    xform, err = build_two_plane_mate(move_plane1, target_plane1, move_plane2, target_plane2, True)
    if xform is None:
        print("Не удалось: " + err)
        return

    ok = transform_with_group(move_id1, xform)
    if not ok:
        print("Не удалось выполнить трансформацию.")
        return

    sc.doc.Views.Redraw()
    print("Сопряжение по двум плоскостям выполнено.")


if __name__ == "__main__":
    main()