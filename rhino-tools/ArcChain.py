# -*- coding: utf-8 -*-
"""
ArcChain — построение составной дуги (цепочки касательных дуг),
где для каждого сегмента задаётся свой радиус и своя длина дуги.

УСТАНОВКА КАК МАКРОС В RHINO 8 (Windows):
1. Сохраните этот файл, например: C:\\RhinoScripts\\arc_chain.py
2. В Rhino наберите команду:  Alias  (или Tools > Options > Aliases > New)
   Имя алиаса:      ArcChain
   Командный макрос:
       -_RunPythonScript "C:\\RhinoScripts\\arc_chain.py"
3. Нажмите OK. Теперь команда ArcChain запускает скрипт.
   (Тот же макрос можно повесить на кнопку панели инструментов.)

Также можно просто открыть команду EditPythonScript, вставить код ниже,
сохранить .py и запускать Play (или тем же макросом выше).

ЛОГИКА:
- Указываете начальную точку и точку, задающую начальное направление.
- Указываете количество сегментов.
- Для каждого сегмента вводите радиус (положительный — поворот влево
  по ходу движения, отрицательный — поворот вправо) и длину дуги
  вдоль этого сегмента.
- Скрипт строит цепочку дуг, касательных друг к другу в стыках,
  объединяет их в одну кривую и подписывает каждый сегмент (R и L).
"""

import rhinoscriptsyntax as rs
import Rhino.Geometry as rg
import scriptcontext as sc
import math


def ArcChain():
    plane = sc.doc.Views.ActiveView.ActiveViewport.ConstructionPlane()

    pt0 = rs.GetPoint("Начальная точка дуги")
    if pt0 is None:
        return

    pt_dir = rs.GetPoint("Точка, задающая начальное направление", pt0)
    if pt_dir is None:
        return

    n = rs.GetInteger("Количество сегментов дуги", 3, 1)
    if n is None:
        return

    # переводим точки в 2D-координаты рабочей плоскости
    rc, u0, v0 = plane.ClosestParameter(pt0)
    rc, u1, v1 = plane.ClosestParameter(pt_dir)
    tx, ty = u1 - u0, v1 - v0
    tlen = math.hypot(tx, ty)
    if tlen < 1e-9:
        print("Начальная точка и точка направления совпадают — направление не определено.")
        return
    tx, ty = tx / tlen, ty / tlen

    # собираем параметры сегментов
    segments = []
    for i in range(n):
        r = rs.GetReal("Радиус сегмента {} из {} (+ влево / - вправо)".format(i + 1, n))
        if r is None:
            return
        if r == 0:
            print("Радиус не может быть равен 0.")
            return
        l = rs.GetReal("Длина дуги сегмента {} из {}".format(i + 1, n))
        if l is None:
            return
        if l <= 0:
            print("Длина дуги должна быть положительной.")
            return
        segments.append((r, l))

    u, v = u0, v0
    arcs = []
    labels = []  # (мировая точка середины, r, l)

    for (r, l) in segments:
        sign = 1.0 if r > 0 else -1.0
        R = abs(r)
        theta = l / R  # угол дуги в радианах

        # левая нормаль к текущему направлению (tx, ty)
        nx, ny = -ty, tx

        # центр дуги
        cu = u + r * nx
        cv = v + r * ny

        # вектор центр -> текущая точка, поворачиваем на угол theta*sign
        vx, vy = u - cu, v - cv
        ang = theta * sign
        cosA, sinA = math.cos(ang), math.sin(ang)
        vx2 = vx * cosA - vy * sinA
        vy2 = vx * sinA + vy * cosA

        u_end = cu + vx2
        v_end = cv + vy2

        tx2 = tx * cosA - ty * sinA
        ty2 = tx * sinA + ty * cosA

        p_start = plane.PointAt(u, v)
        p_end = plane.PointAt(u_end, v_end)
        t_start_world = plane.PointAt(u + tx, v + ty) - p_start

        arc = rg.Arc(p_start, t_start_world, p_end)
        arcs.append(arc)
        labels.append(((p_start + p_end) * 0.5, r, l))

        u, v, tx, ty = u_end, v_end, tx2, ty2

    # добавляем дуги в документ
    curve_ids = []
    for arc in arcs:
        gid = sc.doc.Objects.AddCurve(arc.ToNurbsCurve())
        if gid is not None:
            curve_ids.append(gid)

    if len(curve_ids) > 1:
        joined = rs.JoinCurves(curve_ids, delete_input=True)

    # подписи сегментов
    for (mid_pt, r, l) in labels:
        rs.AddTextDot("R={}  L={}".format(round(r, 2), round(l, 2)), mid_pt)

    sc.doc.Views.Redraw()


ArcChain()