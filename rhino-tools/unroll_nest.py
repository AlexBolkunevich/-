# -*- coding: utf-8 -*-
"""
Развертка и раскладка деталей по слоям материала (Rhino 8, Python 3)
======================================================================

ОПТИМИЗИРОВАННАЯ ВЕРСИЯ:
  - Полный автомат: скрипт сам находит наружную оболочку.
  - Тихий режим: команда _Smash заменена на ядро RhinoCommon (rg.Unroller).
    Вся развёртка происходит в оперативной памяти без вывода текста в командную строку.
  - Максимальная скорость: извлечение, сшивка и развёртка идут без обновления экрана.
  - ПЛОТНАЯ РАСКЛАДКА: Используется алгоритм MaxRects (BSSF) для упаковки деталей на листе.
    Детали сортируются по площади и укладываются в свободные ниши, что экономит материал.
  - ПЛОСКИЕ ДЕТАЛИ БЕЗ РАЗВЁРТКИ: для деталей, которые уже плоские (не гнутые) -
    базовые пластины, косынки, накладки - контур берётся напрямую с самой большой
    плоской грани (см. try_flat_shortcut), без лучевого поиска обшивки и без
    Unroller. Гнутые/фигурные детали по-прежнему разворачиваются полным конвейером.

ДАННЫЕ О СЛОЯХ - ОБЩИЕ С export_to_excel.py:
  Распознавание слоёв (EXCLUDED_KEYWORDS, PREFIX_TAGS, classify_layer и т.п.)
  не дублируется здесь - импортируется напрямую из export_to_excel.py, который
  является основным/финальным файлом выгрузки спецификации. Держите оба файла
  в одной папке. Если поменяете правила распознавания слоёв - меняйте их только
  в export_to_excel.py, здесь ничего трогать не нужно.

  СВЯЗЬ С export_to_excel.py В ОБРАТНУЮ СТОРОНУ: после раскладки на листы этот
  файл записывает результат (сколько ЦЕЛЬНЫХ листов-заготовок ушло и какого они
  размера) в Document User Text документа - под ключом из nesting_usertext_key()
  (импортируется отсюда же). export_to_excel.py читает эти данные при выгрузке
  спецификации для столбцов "Кол-во листов"/"Листы, м2"/"Листы, кг". Порядок
  запуска: сначала unroll_nest.py (раскрой), потом export_to_excel.py (сводка) -
  если для слоя раскрой ещё не выполнялся, соответствующие 3 столбца просто
  останутся пустыми, это не ошибка.
"""

import re
import os
import sys
import rhinoscriptsyntax as rs
import Rhino
import Rhino.Geometry as rg
import scriptcontext as sc

_this_dir = os.path.dirname(os.path.abspath(__file__))
if _this_dir not in sys.path:
    sys.path.insert(0, _this_dir)

# Rhino держит импортированные модули в sys.modules всю сессию: если
# export_to_excel.py уже импортировался раньше (например, предыдущим запуском
# этого же unroll_nest.py) и вы затем ЗАМЕНИЛИ файл на диске новой версией,
# Python по умолчанию отдаст старую версию ИЗ ПАМЯТИ, а не перечитает файл -
# заново запускать через EditPythonScript в той же сессии Rhino будет падать
# на импорте новых имён (ImportError: cannot import name '...'), даже если
# файл на диске правильный. Выбрасываем модуль из кэша перед импортом, чтобы
# всегда подхватывалась актуальная версия без перезапуска Rhino.
if "export_to_excel" in sys.modules:
    del sys.modules["export_to_excel"]

from export_to_excel import (
    EXCLUDED_KEYWORDS,
    PREFIX_TAGS,
    SHEET_TAGS,
    matches_prefix,
    classify_layer,
    is_excluded,
    nesting_usertext_key,
    RESULT_LAYER_ROOT,
)

# ----------------------------------------------------------------------
# НАСТРОЙКИ
# ----------------------------------------------------------------------

GAP = 10.0
SHEET_SPACING = 100.0
GROUP_SPACING = 300.0
# RESULT_LAYER_ROOT ("Раскрой") импортируется из export_to_excel.py, а не
# определяется здесь - export_to_excel.py по этому же значению ИСКЛЮЧАЕТ такие
# слои из ведомости (иначе слой "Раскрой::Лист 2" задваивал бы позицию "Лист 2").
# Если когда-нибудь понадобится переименовать корневой слой раскроя - меняйте
# только в export_to_excel.py.

ALLOW_ROTATION = True

# Подпись над листом раскроя
LABEL_MARGIN_ABOVE = 15.0
LABEL_BLOCK_HEIGHT_MM = 30.0
LABEL_MIN_SCALE = 0.05

CATEGORY_TITLES = {
    "l": u"Лист (Л)",
    "mp": u"Монолитный поликарбонат (Мп)",
    "akp": u"Алюминиевая композитная панель (АКП)",
}

CATEGORY_ORDER = ["l", "mp", "akp"]


def parse_thickness_mm(leaf_display):
    nums = re.findall(r"\d+[.,]?\d*", leaf_display)
    if nums:
        return float(nums[0].replace(u",", u"."))
    return None

def get_scale_to_mm():
    try:
        unit_scale = Rhino.RhinoMath.UnitScale(Rhino.UnitSystem.Millimeters, sc.doc.ModelUnitSystem)
        if unit_scale == 0: return 1.0
        return 1.0 / unit_scale
    except:
        return 1.0

def find_material_layers():
    layer_names = rs.LayerNames() or []
    found = []
    for full_name in layer_names:
        leaf_display = full_name.split(u"::")[-1].strip()
        if is_excluded(leaf_display):
            continue
        tag = classify_layer(leaf_display)
        if tag not in SHEET_TAGS:
            continue
        found.append((full_name, leaf_display, tag))

    order_index = {tag: i for i, tag in enumerate(CATEGORY_ORDER)}
    found.sort(key=lambda item: (order_index.get(item[2], 99), item[1]))
    return found


# ----------------------------------------------------------------------
# АВТО-ОПРЕДЕЛЕНИЕ ОБОЛОЧКИ И БЫСТРАЯ РАЗВЁРТКА
# ----------------------------------------------------------------------

def _get_face_center_and_normal(face):
    amp = rg.AreaMassProperties.Compute(face)
    u = face.Domain(0).Mid
    v = face.Domain(1).Mid
    if amp and amp.Centroid.IsValid:
        rc, u, v = face.ClosestPoint(amp.Centroid)
        if not rc:
            u = face.Domain(0).Mid
            v = face.Domain(1).Mid
    pt = face.PointAt(u, v)
    nrm = face.NormalAt(u, v)
    if face.OrientationIsReversed: nrm = -nrm
    nrm.Unitize()
    return pt, nrm

def _is_skin_face(brep, face_idx, T, tol):
    """Пускает сквозной луч. Если тело пробивается насквозь на расстоянии T — это обшивка."""
    face = brep.Faces[face_idx]
    pt, nrm = _get_face_center_and_normal(face)
    ray_start = pt - nrm * (T * 2.0)
    ray_end = pt + nrm * (T * 2.0)
    line = rg.LineCurve(ray_start, ray_end)
    try:
        rc, _, pts = rg.Intersect.Intersection.CurveBrep(line, brep, tol)
        if not rc: return False
    except:
        return False
    tol_T = max(tol, T * 0.2)
    for p in pts:
        d = pt.DistanceTo(p)
        if d > tol and abs(d - T) < tol_T:
            return True
    return False

def find_outer_shell_auto(brep, T):
    """Автоматически находит наружную оболочку без ручного указания."""
    face_count = brep.Faces.Count
    if face_count == 0: return None
    tol = sc.doc.ModelAbsoluteTolerance if sc.doc.ModelAbsoluteTolerance > 0 else 0.001

    skin_faces = set()
    for i in range(face_count):
        if _is_skin_face(brep, i, T, tol):
            skin_faces.add(i)

    if not skin_faces:
        return None

    # Группируем грани обшивки по связности
    visited = set()
    components = []
    for start in skin_faces:
        if start in visited: continue
        queue = [start]
        visited.add(start)
        comp = []
        while queue:
            cur = queue.pop(0)
            comp.append(cur)
            try:
                neighbors = brep.Faces[cur].AdjacentFaces()
            except:
                neighbors = []
            for nb in neighbors:
                if nb in skin_faces and nb not in visited:
                    visited.add(nb)
                    queue.append(nb)
        components.append(comp)

    # Выбираем компонент с наибольшей площадью (наружная обшивка)
    best_comp = None
    best_area = 0.0
    for comp in components:
        area = 0.0
        for idx in comp:
            amp = rg.AreaMassProperties.Compute(brep.Faces[idx])
            if amp: area += amp.Area
        if area > best_area:
            best_area = area
            best_comp = comp

    return best_comp

def fast_unroll(brep, face_indices):
    """Мгновенно извлекает грани, сшивает и разворачивает через RhinoCommon (rg.Unroller)."""
    tol = sc.doc.ModelAbsoluteTolerance if sc.doc.ModelAbsoluteTolerance > 0 else 0.001
    
    # 1. Извлечение граней как поверхностей
    sub_breps = []
    for idx in face_indices:
        face = brep.Faces[idx]
        srf = face.ToNurbsSurface()
        if srf:
            sub_breps.append(rg.Brep.CreateFromSurface(srf))
        
    if not sub_breps: return None
    
    # 2. Быстрая сшивка
    if len(sub_breps) > 1:
        joined_arr = rg.Brep.JoinBreps(sub_breps, tol)
        if not joined_arr or len(joined_arr) == 0: return None
        pre_smash = joined_arr[0]
    else:
        pre_smash = sub_breps[0]
        
    # 3. Бесшумная развёртка (Smash) через RhinoCommon
    unroller = rg.Unroller(pre_smash)
    unroller.AbsoluteTolerance = tol
    unroller.RelativeTolerance = 0.1
    unroller.ExplodeOutput = False
    
    breps, curves, points, dots = unroller.PerformUnroll()
    
    if not breps or len(breps) == 0: return None
    
    # Сшиваем результат, если развёртка распалась на куски
    if len(breps) > 1:
        joined_flat_arr = rg.Brep.JoinBreps(breps, tol)
        if joined_flat_arr and len(joined_flat_arr) > 0:
            flat_brep = joined_flat_arr[0]
        else:
            flat_brep = breps[0]
    else:
        flat_brep = breps[0]
        
    # Добавляем в документ
    flat_id = sc.doc.Objects.AddBrep(flat_brep)
    return flat_id

def _safe_delete(obj_id):
    try:
        if obj_id and rs.IsObject(obj_id):
            rs.DeleteObject(obj_id)
    except:
        pass

def try_flat_shortcut(brep):
    """Если деталь УЖЕ плоская (не гнутая) - разворачивать нечего. Это самый
    частый случай для толстого листа: базовые пластины, косынки, накладки -
    просто пластина реальной толщины, без изгибов. Для такой детали
    find_outer_shell_auto (лучевой поиск обшивки, рассчитанный на ГНУТЫЕ
    детали) иногда не находит пару граней вообще - и это лишняя работа в
    любом случае, раз разворачивать нечего.

    Берём контур (внешний + все внутренние - отверстия/вырезы, чтобы не
    потерять их в лазерной резке) самой большой ПЛОСКОЙ грани тела напрямую
    и строим по нему плоскую копию - без ray-cast и без Unroller.

    Возвращает id плоской копии или None, если деталь не подходит под этот
    случай (тогда используется полный конвейер find_outer_shell_auto +
    fast_unroll - значит, деталь действительно гнутая/фигурная)."""
    best_face = None
    best_area = -1.0
    total_area = 0.0
    for face in brep.Faces:
        try:
            amp = rg.AreaMassProperties.Compute(face)
            area = amp.Area if amp else 0.0
        except Exception:
            area = 0.0
        total_area += area
        try:
            if not face.IsPlanar(0.01):
                continue
        except Exception:
            continue
        if area > best_area:
            best_area = area
            best_face = face

    if best_face is None or total_area <= 0:
        return None
    # Самая большая грань должна быть заметно больше остальных вместе взятых -
    # так выглядит лицевая грань плоского листа (вторая большая грань - обычно
    # почти такая же по площади задняя сторона, плюс тонкие боковые грани по
    # периметру толщиной T). У гнутой/фигурной детали площадь размазана по
    # многим граням, и такого явного "лидера" не будет.
    if (best_area / total_area) < 0.35:
        return None

    plane_ok, plane = best_face.TryGetPlane(0.01)
    if not plane_ok:
        return None

    loop_curves = []
    for loop in best_face.Loops:
        crv = loop.To3dCurve()
        if crv is not None:
            loop_curves.append(crv)
    if not loop_curves:
        return None

    tol = sc.doc.ModelAbsoluteTolerance if sc.doc.ModelAbsoluteTolerance > 0 else 0.001
    xf = rg.Transform.PlaneToPlane(plane, rg.Plane.WorldXY)
    flat_curves = []
    for crv in loop_curves:
        dup = crv.DuplicateCurve()
        dup.Transform(xf)
        flat_curves.append(dup)

    flat_breps = rg.Brep.CreatePlanarBreps(flat_curves, tol)
    if not flat_breps:
        return None
    return sc.doc.Objects.AddBrep(flat_breps[0])

def flatten_part_fast(obj_id, target_thickness):
    brep = rs.coercebrep(obj_id)
    if brep is None:
        print(u"    [пропущен] объект {0}: не приводится к Brep (не Surface/Polysurface/Extrusion)".format(obj_id))
        return None
    if not brep.IsSolid:
        print(u"    [пропущен] объект {0}: не твердотельный (IsSolid=False) - для развёртки лист "
              u"должен быть настоящим 3D-телом реальной толщины, а не плоской поверхностью/кривой "
              u"или незамкнутым телом".format(obj_id))
        return None

    # target_thickness (из имени слоя, например "8" из "Лист 8мм") - это ВСЕГДА
    # миллиметры по конвенции имени слоя. Но find_outer_shell_auto кидает
    # проверочный луч в РОДНЫХ единицах документа (метры/см/дюймы/...), а не в
    # мм. Без пересчёта луч на "8" в документе с единицами "метры" улетает на
    # 8 МЕТРОВ вместо 8 миллиметров - мимо детали, и обшивка не находится НИ У
    # ОДНОЙ детали слоя сразу (ровно так это и выглядит: массовый, а не точечный
    # отказ). scale_to_mm переводит документ -> мм, поэтому здесь нужен обратный
    # пересчёт (мм -> документ), то есть деление.
    scale_to_mm = get_scale_to_mm()
    target_thickness_doc = target_thickness / scale_to_mm if scale_to_mm else target_thickness

    # Сначала пробуем короткий путь для уже плоских (не гнутых) деталей - самый
    # частый случай для толстого листа (пластины, косынки). Разворачивать
    # нечего, контур берём напрямую с самой большой плоской грани.
    flat_id = try_flat_shortcut(brep)
    if flat_id is not None:
        print(u"    [плоская деталь] объект {0}: уже плоская, контур взят напрямую (без развёртки)".format(obj_id))
    else:
        skin_faces = find_outer_shell_auto(brep, target_thickness_doc)
        if not skin_faces:
            print(u"    [пропущен] объект {0}: не найдена наружная обшивка толщиной {1} мм = {2} в единицах "
                  u"документа (взято из имени слоя) - проверьте, что РЕАЛЬНАЯ толщина этой детали в модели "
                  u"совпадает с толщиной, зашитой в имени слоя (при несовпадении луч-проверка обшивки не "
                  u"срабатывает)".format(obj_id, target_thickness, round(target_thickness_doc, 4)))
            return None

        flat_id = fast_unroll(brep, skin_faces)
        if flat_id is None:
            print(u"    [пропущен] объект {0}: не удалось развернуть/сшить грани обшивки (fast_unroll)".format(obj_id))
            return None

    # Масштабирование в мм (scale_to_mm уже посчитан выше)
    if abs(scale_to_mm - 1.0) > 1e-6:
        rs.ScaleObject(flat_id, rg.Point3d(0,0,0), (scale_to_mm, scale_to_mm, scale_to_mm))

    bbox = rs.BoundingBox(flat_id)
    if not bbox:
        _safe_delete(flat_id)
        return None

    xs = [p.X for p in bbox]
    ys = [p.Y for p in bbox]
    w = max(xs) - min(xs)
    h = max(ys) - min(ys)
    return (flat_id, w, h)


# ----------------------------------------------------------------------
# ПЛОТНАЯ РАСКЛАДКА (MaxRects / BSSF)
# ----------------------------------------------------------------------

class Sheet:
    """Класс листа раскроя с алгоритмом MaxRects для плотной упаковки."""
    def __init__(self, sheet_w, sheet_h, gap, allow_rotation):
        self.sheet_w = sheet_w
        self.sheet_h = sheet_h
        self.gap = gap
        self.allow_rotation = allow_rotation
        # Свободные прямоугольники (x, y, w, h)
        self.free_rects = [(gap, gap, sheet_w - 2 * gap, sheet_h - 2 * gap)]
        self.placements = []

    def try_place(self, w, h, flat_id):
        best_rect = None
        best_cw, best_ch, best_rot = 0, 0, False
        best_short = float('inf')
        best_long = float('inf')

        orientations = [(w, h, False)]
        if self.allow_rotation and abs(w - h) > 1e-6:
            orientations.append((h, w, True))

        # Ищем лучший свободный прямоугольник (Best Short Side Fit)
        for rx, ry, rw, rh in self.free_rects:
            for cw, ch, rot in orientations:
                if rw >= cw and rh >= ch:
                    leftover_h = rh - ch
                    leftover_w = rw - cw
                    short_side = min(leftover_w, leftover_h)
                    long_side = max(leftover_w, leftover_h)
                    
                    if short_side < best_short or (short_side == best_short and long_side < best_long):
                        best_short = short_side
                        best_long = long_side
                        best_rect = (rx, ry, rw, rh)
                        best_cw, best_ch, best_rot = cw, ch, rot

        if not best_rect:
            return False

        px, py, pw, ph = best_rect
        self.placements.append((flat_id, px, py, best_rot, best_cw, best_ch))

        # Разбиваем пересекающиеся свободные прямоугольники
        new_free_rects = []
        for rx, ry, rw, rh in self.free_rects:
            # Если прямоугольник пересекается с размещенной деталью
            if rx < px + best_cw and rx + rw > px and ry < py + best_ch and ry + rh > py:
                # Левый кусок
                if px > rx:
                    new_free_rects.append((rx, ry, px - rx, rh))
                # Правый кусок (с учетом зазора)
                if px + best_cw + self.gap < rx + rw:
                    new_free_rects.append((px + best_cw + self.gap, ry, rx + rw - (px + best_cw + self.gap), rh))
                # Нижний кусок
                if py > ry:
                    new_free_rects.append((rx, ry, rw, py - ry))
                # Верхний кусок (с учетом зазора)
                if py + best_ch + self.gap < ry + rh:
                    new_free_rects.append((rx, py + best_ch + self.gap, rw, ry + rh - (py + best_ch + self.gap)))
            else:
                new_free_rects.append((rx, ry, rw, rh))

        # Очистка: удаляем прямоугольники, которые полностью содержатся в других
        pruned = []
        # Сортируем по площади (от большей к меньшей) для оптимизации
        new_free_rects.sort(key=lambda r: r[2] * r[3], reverse=True)
        for r1 in new_free_rects:
            if r1[2] <= 0 or r1[3] <= 0: continue
            contained = False
            for r2 in pruned:
                if r1[0] >= r2[0] and r1[1] >= r2[1] and r1[0] + r1[2] <= r2[0] + r2[2] and r1[1] + r1[3] <= r2[1] + r2[3]:
                    contained = True
                    break
            if not contained:
                pruned.append(r1)
                
        self.free_rects = pruned
        return True

def nest_parts(flat_parts, sheet_w, sheet_h, gap, allow_rotation=True):
    """Упаковывает детали на листы с помощью алгоритма MaxRects."""
    # Сортируем детали по площади (от больших к маленьким)
    items = list(flat_parts)
    items.sort(key=lambda p: p[1] * p[2], reverse=True)
    
    sheets = []
    for flat_id, w, h in items:
        placed = False
        # Пытаемся разместить на существующих листах
        for sheet in sheets:
            if sheet.try_place(w, h, flat_id):
                placed = True
                break
                
        # Если не помещается, создаем новый лист
        if not placed:
            new_sheet = Sheet(sheet_w, sheet_h, gap, allow_rotation)
            if new_sheet.try_place(w, h, flat_id):
                sheets.append(new_sheet)
            else:
                print(u"Деталь {}x{} мм не помещается ни в один лист {}x{} мм - пропущена.".format(
                    round(w, 1), round(h, 1), sheet_w, sheet_h))

    # Возвращаем списки размещений для каждого листа
    return [sheet.placements for sheet in sheets]

def place_part(flat_id, dest_x, dest_y, rotated):
    if rotated:
        bbox = rs.BoundingBox(flat_id)
        xs = [p.X for p in bbox]; ys = [p.Y for p in bbox]; zs = [p.Z for p in bbox]
        center = ((min(xs)+max(xs))/2.0, (min(ys)+max(ys))/2.0, min(zs))
        rs.RotateObject(flat_id, center, 90.0)
    bbox2 = rs.BoundingBox(flat_id)
    xs2 = [p.X for p in bbox2]; ys2 = [p.Y for p in bbox2]; zs2 = [p.Z for p in bbox2]
    move_vec = (dest_x - min(xs2), dest_y - min(ys2), -min(zs2))
    rs.MoveObject(flat_id, move_vec)

def ensure_layer(name, parent=None):
    full_name = name if parent is None else u"{}::{}".format(parent, name)
    if not rs.IsLayer(full_name): rs.AddLayer(full_name)
    return full_name

def add_centered_label_above(text_lines, center_x, bottom_y, max_width):
    text = u"\n".join(text_lines)
    text_id = rs.AddText(text, rg.Point3d(0, 0, 0), 10.0, "Arial")
    if not text_id: return None
    bbox = rs.BoundingBox(text_id)
    if not bbox: return text_id
    xs = [p.X for p in bbox]; ys = [p.Y for p in bbox]; zs = [p.Z for p in bbox]
    actual_w = max(xs) - min(xs); actual_h = max(ys) - min(ys)
    if actual_w > 1e-9 and actual_h > 1e-9:
        scale_to_h = LABEL_BLOCK_HEIGHT_MM / actual_h
        if actual_w * scale_to_h > max_width: scale_final = max_width / actual_w
        else: scale_final = scale_to_h
        if scale_final < LABEL_MIN_SCALE: scale_final = LABEL_MIN_SCALE
        if abs(scale_final - 1.0) > 1e-6: rs.ScaleObject(text_id, (0,0,0), (scale_final, scale_final, scale_final))
    bbox2 = rs.BoundingBox(text_id)
    xs2 = [p.X for p in bbox2]; ys2 = [p.Y for p in bbox2]; zs2 = [p.Z for p in bbox2]
    move_vec = (center_x - (min(xs2) + max(xs2))/2.0, bottom_y - min(ys2), -min(zs2))
    rs.MoveObject(text_id, move_vec)
    return text_id


# ----------------------------------------------------------------------
# ОСНОВНАЯ ЛОГИКА
# ----------------------------------------------------------------------

def process_material_layer(full_name, leaf_display, tag, y_offset):
    category_title = CATEGORY_TITLES.get(tag, leaf_display)
    ids = rs.ObjectsByLayer(full_name) or []
    if not ids: return 0.0

    thickness = parse_thickness_mm(leaf_display)
    thickness_text = u"{} мм".format(thickness) if thickness is not None else u"не распознана"

    print(u"\n--- {} | слой: '{}' | объектов: {} | толщина: {} ---".format(
        category_title, leaf_display, len(ids), thickness_text))

    if thickness is None:
        print(u"Внимание: не удалось распознать толщину листа из имени слоя '{0}' - в имени должно "
              u"быть число (например 'Лист 8мм'). Раскрой для этого слоя пропущен, данные о "
              u"количестве листов в ведомость не попадут.".format(leaf_display))
        return 0.0

    sheet_w = rs.GetReal(u"[{}] Ширина листа, мм".format(leaf_display), 1500)
    if sheet_w is None: return 0.0
    sheet_h = rs.GetReal(u"[{}] Высота листа, мм".format(leaf_display), 3000)
    if sheet_h is None: return 0.0

    flat_parts = []
    processed_count = 0
    
    # ОТКЛЮЧАЕМ ОБНОВЛЕНИЕ ЭКРАНА
    sc.doc.Views.RedrawEnabled = False
    Rhino.RhinoApp.SetCommandPrompt(u"Идет процесс развёртки деталей... Пожалуйста, подождите.")
    
    for obj_id in ids:
        res = flatten_part_fast(obj_id, target_thickness=thickness)
        if res:
            flat_parts.append(res)
            processed_count += 1
            print(u"  -> Развернуто деталей: {}/{}".format(processed_count, len(ids)))
            
    sc.doc.Views.RedrawEnabled = True

    if not flat_parts:
        print(u"Внимание: ни одна деталь на слое '{0}' не развернулась ({1} объект(ов) проверено, "
              u"0 успешно) - см. причины пропуска по каждому объекту выше. В ведомость по этому "
              u"слою данные о количестве/площади/весе листов не попадут.".format(leaf_display, len(ids)))
        return 0.0

    print(u"Развёртка завершена. Начинается плотная раскладка на листы (MaxRects)...")
    sheets = nest_parts(flat_parts, sheet_w, sheet_h, GAP, ALLOW_ROTATION)

    # Сохраняем результат раскроя (сколько ЦЕЛЬНЫХ листов-заготовок и какого
    # размера потребовалось) в Document User Text - export_to_excel.py читает
    # это оттуда для столбцов "Кол-во листов"/"Листы, м2"/"Листы, кг". Ключ и
    # формат значения заданы в export_to_excel.py (nesting_usertext_key) -
    # ничего не дублируем здесь. Document User Text хранится в самом файле
    # .3dm, так что порядок запуска скриптов (сейчас или после переоткрытия
    # файла) не важен - лишь бы unroll_nest.py отработал раньше.
    if sheets:
        rs.SetDocumentUserText(
            nesting_usertext_key(leaf_display),
            u"{0}|{1}|{2}".format(len(sheets), sheet_w, sheet_h))

    result_layer = ensure_layer(leaf_display, RESULT_LAYER_ROOT)
    rs.CurrentLayer(result_layer)

    group_top_y = y_offset
    for sheet_idx, placements in enumerate(sheets):
        origin_x = sheet_idx * (sheet_w + SHEET_SPACING)
        origin_y = y_offset

        rect = rg.Rectangle3d(rg.Plane.WorldXY, sheet_w, sheet_h).ToNurbsCurve()
        rect.Translate(rg.Vector3d(origin_x, origin_y, 0))
        sc.doc.Objects.AddCurve(rect)

        for flat_id, px, py, rot, cw, ch in placements:
            place_part(flat_id, origin_x + px, origin_y + py, rot)
            rs.ObjectLayer(flat_id, result_layer)

        label_cx = origin_x + sheet_w / 2.0
        label_by = origin_y + sheet_h + LABEL_MARGIN_ABOVE
        line1 = u"{} - {}".format(category_title, leaf_display)
        line2 = u"лист {}/{}".format(sheet_idx + 1, len(sheets))
        label_id = add_centered_label_above([line1, line2], label_cx, label_by, sheet_w - 2 * GAP)

        top_y = origin_y + sheet_h
        if label_id:
            lb = rs.BoundingBox(label_id)
            if lb: 
                top_y = max(top_y, max(p.Y for p in lb))
        group_top_y = max(group_top_y, top_y)

    sc.doc.Views.Redraw()
    return (group_top_y - y_offset) + 60.0

def main():
    materials = find_material_layers()
    if not materials:
        print(u"Слои материалов не найдены.")
        return

    y_offset = 0.0
    any_processed = False
    for full_name, leaf_display, tag in materials:
        used_height = process_material_layer(full_name, leaf_display, tag, y_offset)
        if used_height > 0:
            any_processed = True
            y_offset += used_height + GROUP_SPACING

    if any_processed: print(u"\nГотово!")
    else: print(u"\nНичего не обработано.")

if __name__ == "__main__":
    main()