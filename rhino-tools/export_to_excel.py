# -*- coding: utf-8 -*-
"""
Rhino 8 macro: экспорт спецификации по слоям в Excel.

ЧТО ДЕЛАЕТ:
  Столбец № - Наименование        : имя слоя (все слои, кроме Point/Default/Свет). Для Л/Мп/АКП,
                                     если для слоя уже выполнялся раскрой в unroll_nest.py, к имени
                                     добавляется размер листа-заготовки: "Л 2" -> "Л 2 - 1250х2500".
  Столбец   - Вес, кг             : слои Т, У, П, Дт (металл), Л (лист-металл),
                                     Мп (монолитный поликарбонат), АКП (алюмокомпозит), Б (бетон)
  Столбец   - Площадь, м2         : площадь объектов слоя (замкнутые плоские кривые/поверхности)
  Столбец   - Длина, м.п.         : суммарная длина объектов слоя (для ВСЕХ слоёв)
  Столбец   - Лазерная резка, м.п.: только для "листовых" слоёв Л/Мп/АКП - длина контура
                                     (внешнего и всех внутренних - отверстия/вырезы) грани
                                     детали с наибольшей площадью
  Столбец   - Объём, м3           : фактический объём тела (в первую очередь для Б - бетон,
                                     но считается для любого твёрдотельного объекта)
  Столбец   - Кол-во листов       : только для Л/Мп/АКП - сколько ЦЕЛЬНЫХ ЗАГОТОВОК потребуется
                                     купить/раскроить (не деталей!). Берётся из раскроя, который
                                     выполняет unroll_nest.py (см. тот файл) - если его не запускали
                                     для этого слоя, столбец пустой, это не ошибка.
  Столбец   - Листы, м2           : суммарная площадь этих заготовок (кол-во x ширина x высота
                                     листа) - площадь ЗАКУПКИ, отличается от столбца "Площадь"
                                     (площадь самих деталей без учёта отходов раскроя).
  Столбец   - Листы, кг           : вес этих заготовок (площадь листов x толщина x плотность).

  Таблица разбита на блоки, КАЖДЫЙ со своим итогом ("ИТОГО") сразу под блоком,
  и отделён от следующего 1 пустой строкой. Порядок блоков:
    1. Металл и прочее (Т/У/П/Л/Дт)   - без заливки
    2. Д - доска                      (заливка бледно-зелёная)
    3. АКП - алюмокомпозитная панель  (заливка бледно-красная)
    4. Мп - монолитный поликарбонат   (заливка бледно-голубая)
    5. Сл - светодиодная лента        (заливка бледно-жёлтая, только длина)
    6. Б - бетон                      (заливка бледно-серая, вес по фактическому объёму тела)
    7. Нераспознано - слои, чьё имя не подошло ни под один код категории
       (заливка насыщенно-красная - сигнал "проверьте/переименуйте слой").
       Раньше такие слои молча попадали в блок "Металл и прочее" и терялись
       среди настоящих профилей - теперь всегда отдельным блоком в самом низу.
  Шапка таблицы - бледно-оранжевая. Сквозная нумерация позиций в столбце "№".

  Рядом с сохранённым .xlsx (тот же путь, расширение заменено на
  ".summary.json") пишется машиночитаемая сводка ИТОГОВ ПО ТЕГАМ
  (не по отдельным слоям) - вес/площадь/листы по каждой паре (тег,
  нержавейка). Она нужна merge_specs_to_business.py (см. в этой же папке),
  который переносит такие сводки С НЕСКОЛЬКИХ моделей новыми строками в
  бизнес-таблицу (напр. "_______12.08.xlsx", таблица БазаДанных3 на листе
  "Расчетный"). Если не удалось сохранить .xlsx (путь не указан) - сводка
  тоже не пишется, это не ошибка.

  СРАЗУ ПОСЛЕ сохранения спецификации скрипт спрашивает (да/нет), перенести
  ли её в СЕГОДНЯШНИЙ РАСЧЁТ - прямо здесь, через COM-автоматизацию того же
  Excel, без Python-пакетов (openpyxl внутри Rhino всё равно недоступен).
  Ответ "нет" (или Esc) - ничего, кроме уже сохранённой спецификации, не
  происходит. Ответ "да":
    1. Спрашивает РАБОЧУЮ ПАПКУ (там должен лежать файл-шаблон - имя
       содержит "ШАБЛОН" - и/или уже начатые дневные расчёты).
    2. Ищет в этой папке файл "Таблица расчёта_<сегодняшняя дата>.xlsx".
       Если его ещё нет - делает копию шаблона под этим именем (новый
       расчёт на сегодня). Если уже есть (кто-то уже переносил в него
       сегодня) - открывает и делает его резервную копию (на случай
       ошибки).
    3. Спрашивает код товара (для имени листа, например "ВПСД-1.1") и
       название - лист текущей спецификации ("Спецификация") копируется в
       дневной расчёт под именем "<код>-Спецификация".
    4. В таблицу БазаДанных3 листа "Расчетный" дописывается НОВАЯ СТРОКА -
       но материалы в ней это НЕ готовые числа, а ФОРМУЛЫ-ССЫЛКИ на
       конкретные ячейки только что встроенного листа спецификации
       (например "='ВПСД-1.1-Спецификация'!L14") - поправишь строку в
       спецификации, пересчитается и здесь. Какой тег в какую колонку и
       по какой ячейке - см. merge_into_daily_workbook() ниже и докстринг
       business_material_map.py.
    5. Если материал, на который скрипт собирается сослаться, отсутствует
       в листе "сводная материалов" - строка туда добавляется автоматически
       (название + единица измерения), ЦЕНА остаётся пустой и подсвечена -
       впишите её вручную.
  Книга дневного расчёта НЕ сохраняется скриптом сама - остаётся открытой,
  проверьте новую строку/лист и сохраните вручную (Ctrl+S).

  Отдельно остаётся merge_specs_to_business.py (см. в этой же папке) -
  офлайн-перенос через openpyxl (СТАРЫЙ механизм, готовыми числами, без
  встраивания листа спецификации) для запуска вне Rhino, если такой сценарий
  когда-нибудь понадобится - но основной путь теперь этот.

КАК ЗАПУСТИТЬ:
  1. В Rhino 8 введите команду:  EditPythonScript
  2. File > Open... выберите этот файл, либо просто вставьте его содержимое.
  3. Нажмите Run (F5).
  Либо повесьте на кнопку панели макрос:
     ! _-RunPythonScript "C:\путь\до\export_to_excel.py"

ТРЕБОВАНИЯ:
  - Windows + установленный Microsoft Excel (используется COM-автоматизация).
  - Объекты профилей (Т/У/П/Дт/Д) могут быть КРИВЫМИ (линия/полилиния по оси профиля)
    ИЛИ объектами Extrusion (созданы через ExtrudeCrv/Pipe и т.п.), ИЛИ твердотельными
    Polysurface (например, результат команды Pipe/BooleanUnion) - длина в этом случае
    берётся по самому длинному ребру тела. Блок-вставки (Block Instance) поддерживаются
    грубо (по диагонали габаритного бокса) - лучше их разбить (Explode) перед экспортом.
  - Размеры/толщина зашиты в ИМЯ СЛОЯ, разделитель - любой нецифровой символ
    ("x", "х", "*", "-" и т.п.), например:
        "Т 20х2"        -> круглая труба: наружный диаметр 20 мм, стенка 2 мм
        "Т 100x100x3"   -> кв./прямоуг. труба: сторона 100х100 мм, стенка 3 мм
        "У 50х5"        -> равнополочный уголок: полка 50 мм, толщина 5 мм
        "У 32x32x3"     -> уголок: полки 32х32 мм, толщина 3 мм
        "П 40х4"        -> полоса: ширина 40 мм, толщина 4 мм
        "Пр 12"         -> круглый пруток диаметром 12 мм
        "Пр 20х20"      -> квадратный/прямоугольный пруток 20х20 мм
        "Пф С8-0.5"     -> профлист - вес берётся из PROFLIST_WEIGHT_PER_M2 по ТОЧНОМУ имени слоя;
        "Шв 10П"        -> швеллер №10, серия П (параллельные грани) - вес ТОЛЬКО из MANUAL_WEIGHTS,
                           сечение сложное (со скруглениями), формулой не считается
        "Триплекс 6+6"  -> многослойное стекло, толщина = сумма слоёв (6+6=12мм), плотность стекла
                           если марки там нет - запасной расчёт: площадь x толщина x плотность x коэф.раскроя
        "Л 2"           -> лист металл: толщина 2 мм
        "Мп 10"         -> монолитный поликарбонат толщиной 10 мм
        "АКП 4"         -> алюмокомпозитная панель толщиной 4 мм
        "Дт 10"         -> двутавр №10 -> берётся из таблицы MANUAL_WEIGHTS (см. ниже)
        "Д 40х100"      -> доска (только длина, для веса не используется)
        "Сл ..."        -> светодиодная лента (только длина)
        "Б ..."         -> бетон (вес по объёму тела)
  - Для Л/Мп/АКП/Б вес считается по ФАКТИЧЕСКОМУ ОБЪЁМУ тела (если объект - солид) -
    это точно и не зависит от толщины в имени слоя. Если объём недоступен (объект -
    плоская кривая без толщины), для Л/Мп/АКП вес считается как площадь x толщина
    (толщина берётся из имени слоя).
  - РАСПОЗНАВАНИЕ КАТЕГОРИИ СЛОЯ: слой относится к категории, если его имя начинается
    с кода категории (Т/У/П/Л/Б/Д/Дт/Мп/АКП/Сл), НАПИСАННОГО КИРИЛЛИЦЕЙ (можно полным
    словом: "Труба...", "Лист...", "Доска...", "Бетон..." и т.п.) - ИЛИ с точно такого
    же кода, набранного латинскими буквами-двойниками (T/А/K/M/P/C/H/O/E/X/Y и т.п.),
    но ТОЛЬКО если сразу после кода идёт пробел, цифра или конец строки - это защищает
    от случайного срабатывания на служебных слоях Rhino вроде "Tangents", "Text" и т.п.,
    которые начинаются с похожей буквы, но не являются кодом категории.

ВАЖНО - НАСТРОЙТЕ ПОД СЕБЯ:
  - Плотности материалов (кг/м3) ниже - ориентировочные, уточните по факту материала:
    сталь 7850, поликарбонат ~1200, АКП ~1500 (композит - сильно зависит от конструкции
    панели, лучше проверить по паспорту), бетон ~2400 (зависит от марки).
  - Формулы для трубы/уголка/полосы - приближённые (без радиусов скругления у уголка).
    Для двутавра и для профилей, где числа не удалось распознать, вес берётся
    из словаря MANUAL_WEIGHTS ниже - ЗАПОЛНИТЕ ЕГО реальными значениями кг/м из сортамента.
  - Если какой-то слой не нашёл вес - в консоли Rhino появится предупреждение,
    и в Excel по нему будет 0, чтобы это было заметно.
"""

import rhinoscriptsyntax as rs
import Rhino
import System
import re
import math
import io
import json
import os
import sys
import shutil
import datetime

_this_dir = os.path.dirname(os.path.abspath(__file__))
if _this_dir not in sys.path:
    sys.path.insert(0, _this_dir)

# Тот же приём, что и в unroll_nest.py при импорте ОТСЮДА - см. комментарий
# там: Rhino кэширует импортированные модули в sys.modules на всю сессию,
# сбрасываем кэш, чтобы при замене business_material_map.py на диске не
# подхватывалась старая версия без перезапуска Rhino.
if "business_material_map" in sys.modules:
    del sys.modules["business_material_map"]

from business_material_map import (
    SHEET_NAME as BUSINESS_SHEET_NAME,
    TABLE_NAME as BUSINESS_TABLE_NAME,
    MATERIAL_LABEL_ROW as BUSINESS_MATERIAL_LABEL_ROW,
    adjust_bare_row_refs,
    SUMMARY_SHEET_NAME,
    SUMMARY_TABLE_NAME,
    SUMMARY_CATEGORY_COL,
    SUMMARY_NAME_COL,
    SUMMARY_UNIT_COL,
    SUMMARY_PRICE_COL,
    MISSING_PRICE_FILL_RGB,
    CATEGORY_LINK_MAP,
    sheet_material_name,
    laser_cut_material_name,
    find_column_by_prefix_and_thickness,
    find_column_by_prefix_and_dims,
    find_triplex_column,
    find_column_by_keyword,
    tag_summary_category,
    LED_KEYWORDS,
    PAINT_KEYWORDS,
    TREATMENT_KEYWORDS,
    TRIPLEX_PREFIX,
)

# ======================= НАСТРОЙКИ (правьте под себя) =======================

EXCLUDED_KEYWORDS = [u"point", u"poin", u"default", u"свет", u"light",
                     u"tangents", u"curves", u"make2d"]

# Корневой слой, под которым unroll_nest.py складывает развёрнутые/разложенные
# по листам детали. ЕДИНСТВЕННЫЙ источник этого значения - unroll_nest.py
# импортирует его ОТСЮДА (`from export_to_excel import ... RESULT_LAYER_ROOT`),
# не держите вторую копию там. Эти слои называются, например, "Раскрой::Лист 2" -
# и КЛАССИФИКАЦИЯ, и отображаемое имя ниже берутся только из хвоста после "::"
# (см. classify_layer/leaf_display в main()), поэтому такой слой выглядел бы как
# ВТОРОЙ слой "Лист 2" - задвоение позиции в ведомости с данными не по исходным
# деталям, а по их развёрнутым копиям для раскроя. Эти слои - служебная геометрия
# для раскладки, а не отдельные позиции состава, поэтому целиком пропускаются
# при выгрузке (см. main()).
RESULT_LAYER_ROOT = u"Раскрой"

STEEL_DENSITY = 7850.0
STAINLESS_DENSITY = 7950.0  # нержавеющая сталь - слои с меткой "Н" после кода (Т/У/П/Пр/Л)
POLYCARBONATE_DENSITY = 1200.0
ACP_DENSITY = 1500.0
CONCRETE_DENSITY = 2400.0
GLASS_DENSITY = 2500.0  # триплекс/стекло

MANUAL_WEIGHTS = {
    # u"Дт 10": 9.46,
    # u"Дт 12": 11.5,
    u"Шв 10П": 8.59,   # ГОСТ 8240-97, швеллер с параллельными гранями, h=100 b=46 s=4.5 t=7.6
    # u"Шв 12П": 10.4,
    # u"Шв 16П": 14.2,
    # u"Шв 20П": 18.4,
    u"Уголок 70х5": 5.38,     # ГОСТ 8509-93, равнополочный (формула даёт ~5.30, без учёта радиусов)
    u"Уголок 100х10": 15.1,   # ГОСТ 8509-93, равнополочный (формула даёт ~14.92)
    # "Уголок 40х2" в стандартный ГОСТ 8509-93 не входит (мин. толщина для полки 40мм - 3мм) -
    # похоже на гнутый тонкостенный профиль по другому ТУ, для него оставлена формула
}

# Вес профлиста, кг/м2 - ТОЧНОЕ имя слоя -> вес по паспорту производителя.
# Это самый надёжный способ (учитывает реальный профиль/марку), заполните под свои листы.
PROFLIST_WEIGHT_PER_M2 = {
    # u"Пф С8-0.5": 4.8,
    # u"Пф Н60-0.7": 8.0,
}

# Коэффициент раскроя для профлиста (запасной вариант, если марки нет в PROFLIST_WEIGHT_PER_M2):
# реального металла на гофру уходит больше, чем плоская площадь - обычно 1.1-1.2
PROFLIST_DEVELOP_COEF = 1.15

# Рабочая (перекрываемая) ширина листа, мм - НЕ полная ширина, а с учётом нахлёста при монтаже.
# Например для С8-1150 полная ширина 1150 мм, а рабочая обычно ~1100 мм.
# Ключ - ТОЧНОЕ имя слоя. Если тут не найдётся - скрипт попробует угадать
# по числу в диапазоне 500-1500 из имени слоя, иначе используется площадь по геометрии.
PROFLIST_WORKING_WIDTH_MM = {
    # u"Профлист С-8x0.5 1150-A (ECOSTEEL-01-Сосна-0,5)": 1100,
}

# Вес крепежа (болт/шайба/гайка), кг/шт - запасной вариант, если объект не твердотельный
# (тогда вес по объёму посчитать нельзя). Ключ - ТОЧНОЕ имя слоя.
FASTENER_WEIGHT_PER_PIECE = {
    # u"Болт М8": 0.02,
    # u"Шайба М8": 0.003,
    # u"Гайка М8": 0.006,
}

# Латинские буквы, визуально неотличимые от кириллических - используются ТОЛЬКО
# при проверке кода категории в начале имени слоя (см. matches_prefix ниже),
# и только если сразу после кода идёт пробел/цифра/конец строки.
CONFUSABLE_LATIN_TO_CYRILLIC = {
    u"A": u"А", u"a": u"а",
    u"B": u"В", u"b": u"в",
    u"C": u"С", u"c": u"с",
    u"E": u"Е", u"e": u"е",
    u"H": u"Н", u"h": u"н",
    u"K": u"К", u"k": u"к",
    u"M": u"М", u"m": u"м",
    u"O": u"О", u"o": u"о",
    u"P": u"Р", u"p": u"р",
    u"T": u"Т", u"t": u"т",
    u"X": u"Х", u"x": u"х",
    u"Y": u"У", u"y": u"у",
}

# Коды категорий в порядке проверки (более специфичные - раньше общих:
# "Дт" раньше "Д", "АКП"/"Мп"/"Сл" раньше однобуквенных).
PREFIX_TAGS = [
    (u"Дт", "dt"),
    (u"Шв", "channel"),
    (u"Шайба", "washer"),
    (u"АКП", "akp"),
    (u"Мп", "mp"),
    (u"Сл", "sl"),
    (u"Профлист", "proflist"),
    (u"Пф", "proflist"),
    (u"Пр", "rod"),
    (u"Триплекс", "triplex"),
    (u"Т", "t"),
    (u"У", "u"),
    (u"П", "p"),
    (u"Л", "l"),
    (u"Болт", "bolt"),
    (u"Гайка", "nut"),
    (u"Брус", "d"),  # ДО "Б" (бетон) - иначе "Брус 50х30" совпал бы с префиксом бетона
    (u"Б", "b"),
    (u"Д", "d"),
]

# ==============================================================================


def _normalize_confusables(s):
    return u"".join(CONFUSABLE_LATIN_TO_CYRILLIC.get(ch, ch) for ch in s)


def matches_prefix(leaf_display, cyrillic_prefix):
    """True, если leaf_display относится к категории cyrillic_prefix:
    - прямое совпадение (уже кириллица, любое продолжение слова - 'Лист', 'Труба 20х2' и т.п.)
    - ИЛИ те же буквы латиницей (визуальные двойники), но ТОЛЬКО если сразу после
      кода идёт пробел/цифра/конец строки (чтобы не срабатывать на 'Tangents' и т.п.)"""
    if leaf_display.startswith(cyrillic_prefix):
        return True
    n = len(cyrillic_prefix)
    head = leaf_display[:n]
    if _normalize_confusables(head) == cyrillic_prefix:
        rest = leaf_display[n:n + 1]
        if rest == u"" or rest == u" " or rest.isdigit():
            return True
    return False


def classify_layer(leaf_display):
    """Возвращает тег категории ('t','u','p','l','b','d','dt','mp','akp','sl')
    или None, если слой не относится ни к одной известной категории."""
    for prefix, tag in PREFIX_TAGS:
        if matches_prefix(leaf_display, prefix):
            return tag
    return None


def has_stainless_marker(leaf_display):
    """True, если сразу после кода/названия материала (до первой цифры) отдельным
    словом стоит 'Н' (нержавейка) - например 'Труба Н 40х40х2' или 'Т Н 40х40х2'.
    Актуально только для Т/У/П - проверяется в основном цикле."""
    m = re.match(u"^([^\\d]*)", leaf_display)
    prefix_text = m.group(1) if m else u""
    tokens = prefix_text.split()
    for tok in tokens:
        if _normalize_confusables(tok) == u"Н":
            return True
    return False


def is_excluded(leaf_display):
    low = leaf_display.strip().lower()
    for kw in EXCLUDED_KEYWORDS:
        if kw in low:
            return True
    return False


def parse_dims(leaf_name):
    nums = re.findall(r"\d+[.,]?\d*", leaf_name)
    return [float(n.replace(",", ".")) for n in nums]


def object_length_m(obj_id, scale_len):
    if rs.IsCurve(obj_id):
        try:
            length = rs.CurveLength(obj_id)
            if length:
                return length * scale_len
        except Exception:
            pass
        return 0.0

    if rs.ObjectType(obj_id) == Rhino.DocObjects.ObjectType.Extrusion:
        try:
            geom = rs.coercegeometry(obj_id)
            if geom is not None:
                p0 = geom.PathStart
                p1 = geom.PathEnd
                return p0.DistanceTo(p1) * scale_len
        except Exception:
            pass
        return 0.0

    if rs.IsPolysurface(obj_id) or rs.IsSurface(obj_id):
        try:
            brep = rs.coercebrep(obj_id)
            if brep is not None:
                # Сначала ищем самое длинное ПРЯМОЕ ребро - это надёжно задаёт направление оси.
                # Круглые/дуговые рёбра (например торцевая окружность трубы) намеренно
                # игнорируются на этом шаге: для короткой трубы длина окружности торца
                # может оказаться БОЛЬШЕ длины самой трубы, и по кривому ребру ось
                # определилась бы неверно.
                longest_edge = None
                max_len = 0.0
                for edge in brep.Edges:
                    try:
                        if not edge.IsLinear():
                            continue
                    except Exception:
                        continue
                    e_len = edge.GetLength()
                    if e_len > max_len:
                        max_len = e_len
                        longest_edge = edge

                # Запасной вариант - если прямых рёбер вообще нет (круглая труба/пруток
                # БЕЗ ШВА: гладкая цилиндрическая грань, торцы - плоские круглые грани,
                # ни одного прямого ребра в теле). Раньше здесь брали самое длинное ребро
                # СРЕДИ ВСЕХ - а это как раз та ошибка, от которой предостерегает комментарий
                # выше: для короткой толстой трубы длина окружности торца может оказаться
                # больше длины самой трубы, и в качестве "длины" по факту возвращался бы
                # периметр торца. Вместо этого ищем среди ВСЕХ плоских граней тела (обычно
                # это и есть торцы) пару с максимальным расстоянием между центроидами -
                # это и есть длина трубы по оси, независимо от формы кромки.
                if longest_edge is None:
                    flat_centroids = []
                    for face in brep.Faces:
                        try:
                            if not face.IsPlanar(1e-6):
                                continue
                            amp = Rhino.Geometry.AreaMassProperties.Compute(face)
                            if amp is not None:
                                flat_centroids.append(amp.Centroid)
                        except Exception:
                            continue

                    if len(flat_centroids) >= 2:
                        best_dist = 0.0
                        for i in range(len(flat_centroids)):
                            for j in range(i + 1, len(flat_centroids)):
                                d = flat_centroids[i].DistanceTo(flat_centroids[j])
                                if d > best_dist:
                                    best_dist = d
                        if best_dist > 1e-9:
                            return best_dist * scale_len

                    # совсем запасной вариант (нет ни прямых рёбер, ни хотя бы двух
                    # плоских граней) - как раньше, самое длинное ребро среди всех
                    for edge in brep.Edges:
                        e_len = edge.GetLength()
                        if e_len > max_len:
                            max_len = e_len
                            longest_edge = edge

                if longest_edge is not None:
                    p0 = longest_edge.PointAtStart
                    p1 = longest_edge.PointAtEnd
                    direction = p1 - p0
                    if direction.Length > 1e-9:
                        direction.Unitize()
                        # Длина = проекция ВСЕХ вершин тела на эту ось (макс - мин).
                        # Устойчиво к скруглениям/фаскам на торцах и к отверстиям.
                        min_proj = None
                        max_proj = None
                        for v in brep.Vertices:
                            vec = v.Location - p0
                            proj = vec * direction
                            if min_proj is None or proj < min_proj:
                                min_proj = proj
                            if max_proj is None or proj > max_proj:
                                max_proj = proj
                        if min_proj is not None and max_proj is not None:
                            span = max_proj - min_proj
                            if span > max_len:
                                return span * scale_len
                    return max_len * scale_len
        except Exception:
            pass
        return 0.0

    if rs.IsBlockInstance(obj_id):
        try:
            bbox = rs.BoundingBox(obj_id)
            if bbox:
                diag = bbox[0].DistanceTo(bbox[6])
                return diag * scale_len
        except Exception:
            pass

    return 0.0


def get_largest_face(obj_id):
    try:
        brep = None
        if rs.IsPolysurface(obj_id) or rs.IsSurface(obj_id):
            brep = rs.coercebrep(obj_id)
        elif rs.ObjectType(obj_id) == Rhino.DocObjects.ObjectType.Extrusion:
            geom = rs.coercegeometry(obj_id)
            if geom is not None:
                brep = geom.ToBrep(True)
        if brep is None:
            return None, 0.0
        best_face = None
        best_area = -1.0
        for face in brep.Faces:
            amp = Rhino.Geometry.AreaMassProperties.Compute(face)
            area = amp.Area if amp else 0.0
            if area > best_area:
                best_area = area
                best_face = face
        if best_face is None:
            return None, 0.0
        return best_face, best_area
    except Exception:
        return None, 0.0


def object_volume_m3(obj_id, scale_len):
    scale_volume = scale_len ** 3
    try:
        if rs.IsPolysurface(obj_id) or rs.IsSurface(obj_id):
            vol_info = rs.SurfaceVolume(obj_id)
            if vol_info:
                return vol_info[0] * scale_volume
    except Exception:
        pass
    return 0.0


def laser_cut_length_m(obj_id, scale_len):
    if rs.IsCurve(obj_id):
        try:
            length = rs.CurveLength(obj_id)
            if length:
                return length * scale_len
        except Exception:
            pass
        return 0.0

    best_face, _ = get_largest_face(obj_id)
    if best_face is None:
        return 0.0

    try:
        total = 0.0
        for loop in best_face.Loops:
            crv = loop.To3dCurve()
            if crv is not None:
                total += crv.GetLength()
        return total * scale_len
    except Exception:
        return 0.0


def sheet_area_and_laser_m(obj_id, scale_len):
    """Площадь и длина лазерной резки для листовых материалов (Л/Мп/АКП) за
    ОДИН проход. Раньше площадь и резка считались отдельными вызовами
    object_area_m2()+laser_cut_length_m(), каждый из которых для
    Surface/Polysurface заново вызывал get_largest_face() - то есть
    AreaMassProperties.Compute() по всем граням тела считался дважды на
    каждую деталь. Здесь largest face ищется один раз и площадь/резка
    берутся из него. Результат идентичен старым функциям в каждой ветке
    (кривая / Extrusion / Mesh / Surface-Polysurface)."""
    scale_area = scale_len * scale_len

    if rs.IsCurve(obj_id):
        area_m2 = 0.0
        try:
            if rs.IsCurveClosed(obj_id) and rs.IsCurvePlanar(obj_id):
                area_info = rs.CurveArea(obj_id)
                if area_info:
                    area_m2 = area_info[0] * scale_area
        except Exception:
            pass
        laser_m = 0.0
        try:
            length = rs.CurveLength(obj_id)
            if length:
                laser_m = length * scale_len
        except Exception:
            pass
        return area_m2, laser_m

    if rs.IsMesh(obj_id):
        area_m2 = 0.0
        try:
            area_info = rs.MeshArea(obj_id)
            if area_info:
                area_m2 = area_info[0] * scale_area
        except Exception:
            pass
        return area_m2, 0.0

    # Extrusion сюда тоже попадает (как и раньше в object_area_m2/laser_cut_length_m):
    # площадь для него намеренно НЕ считается по largest face (сохраняем старое
    # поведение), а резка - считается, largest face это умеет через get_largest_face.
    is_extrusion = rs.ObjectType(obj_id) == Rhino.DocObjects.ObjectType.Extrusion

    best_face, best_area = get_largest_face(obj_id)
    laser_m = 0.0
    if best_face is not None:
        try:
            total = 0.0
            for loop in best_face.Loops:
                crv = loop.To3dCurve()
                if crv is not None:
                    total += crv.GetLength()
            laser_m = total * scale_len
        except Exception:
            pass

    if is_extrusion or best_face is None:
        area_m2 = 0.0
    else:
        area_m2 = best_area * scale_area

    return area_m2, laser_m


def object_area_m2(obj_id, scale_len):
    scale_area = scale_len * scale_len

    if rs.ObjectType(obj_id) == Rhino.DocObjects.ObjectType.Extrusion:
        return 0.0

    try:
        if rs.IsCurve(obj_id) and rs.IsCurveClosed(obj_id) and rs.IsCurvePlanar(obj_id):
            area_info = rs.CurveArea(obj_id)
            if area_info:
                return area_info[0] * scale_area
        if rs.IsSurface(obj_id) or rs.IsPolysurface(obj_id):
            _, best_area = get_largest_face(obj_id)
            if best_area:
                return best_area * scale_area
        if rs.IsMesh(obj_id):
            area_info = rs.MeshArea(obj_id)
            if area_info:
                return area_info[0] * scale_area
    except Exception:
        pass
    return 0.0


def pipe_outer_area_m2(leaf_display, length_m):
    dims = parse_dims(leaf_display)
    if len(dims) >= 3:
        a, b = dims[0], dims[1]
        perimeter_mm = 2.0 * (a + b)
        return perimeter_mm * 1e-3 * length_m
    if len(dims) == 2:
        D = dims[0]
        return math.pi * D * 1e-3 * length_m
    return None


def board_area_m2(leaf_display, length_m):
    """Площадь доски = полная боковая поверхность (как для покраски):
    периметр сечения (из имени слоя, мм) x длина доски."""
    dims = parse_dims(leaf_display)
    if len(dims) >= 2:
        perimeter_mm = 2.0 * (dims[0] + dims[1])
        return perimeter_mm * 1e-3 * length_m
    if len(dims) == 1:
        perimeter_mm = 4.0 * dims[0]
        return perimeter_mm * 1e-3 * length_m
    return None


def proflist_area_m2(leaf_display, length_m):
    """Площадь покрытия профлиста для закупки = рабочая (перекрываемая) ширина x длина листа.
    Ширина берётся из PROFLIST_WORKING_WIDTH_MM (точное имя слоя), а если там нет -
    ищется правдоподобное число (500-1500 мм) прямо в имени слоя."""
    width_mm = PROFLIST_WORKING_WIDTH_MM.get(leaf_display)
    if width_mm is None:
        dims = parse_dims(leaf_display)
        candidates = [d for d in dims if 500.0 <= d <= 1500.0]
        if candidates:
            width_mm = max(candidates)
    if width_mm is None:
        return None
    return width_mm * 1e-3 * length_m


NESTING_INFO_PREFIX = u"РаскройЛистов::"


def nesting_usertext_key(leaf_display):
    """Ключ Document User Text, под которым unroll_nest.py сохраняет результат
    раскроя (кол-во листов-заготовок и их размер) для данного слоя, а этот файл
    его потом читает. Document User Text хранится в самом файле .3dm - значит
    переживает закрытие/переоткрытие файла и не требует, чтобы оба скрипта
    выполнялись в одной сессии. ЕДИНСТВЕННЫЙ источник этого ключа - если меняешь
    формат, меняй только здесь, unroll_nest.py импортирует эту функцию напрямую."""
    return u"{0}{1}".format(NESTING_INFO_PREFIX, leaf_display)


def sheet_nesting_totals(tag, leaf_display, is_stainless):
    """Кол-во/площадь/вес РЕАЛЬНЫХ листов-заготовок (не деталей на них) и их
    размер (ширина/высота, мм), взятые из раскроя, который выполнил
    unroll_nest.py и записал в Document User Text для этого же слоя (см.
    nesting_usertext_key). Возвращает (sheet_count, sheets_area_m2,
    sheets_weight_kg, sheet_w_mm, sheet_h_mm). Если раскрой для слоя ещё не
    запускали - все значения нулевые, это не ошибка, просто нет данных."""
    raw = rs.GetDocumentUserText(nesting_usertext_key(leaf_display))
    if not raw:
        return 0, 0.0, 0.0, 0.0, 0.0

    try:
        parts = raw.split(u"|")
        sheet_count = int(float(parts[0]))
        sheet_w_mm = float(parts[1])
        sheet_h_mm = float(parts[2])
    except (ValueError, IndexError):
        print(u"Внимание: не удалось разобрать данные раскроя для слоя '{0}' (значение '{1}')".format(leaf_display, raw))
        return 0, 0.0, 0.0, 0.0, 0.0

    sheets_area_m2 = sheet_count * sheet_w_mm * sheet_h_mm * 1e-6

    dims = parse_dims(leaf_display)
    if not dims:
        print(u"Внимание: не удалось распознать толщину листа '{0}' для веса заготовок из раскроя".format(leaf_display))
        return sheet_count, sheets_area_m2, 0.0, sheet_w_mm, sheet_h_mm
    t_mm = dims[0]

    if tag == "l":
        density = STAINLESS_DENSITY if is_stainless else STEEL_DENSITY
    elif tag == "mp":
        density = POLYCARBONATE_DENSITY
    elif tag == "akp":
        density = ACP_DENSITY
    else:
        density = STEEL_DENSITY

    sheets_weight_kg = sheets_area_m2 * (t_mm * 1e-3) * density
    return sheet_count, sheets_area_m2, sheets_weight_kg, sheet_w_mm, sheet_h_mm


def sheet_weight_kg(leaf_display, density, volume_m3, area_m2, material_label):
    if volume_m3 and volume_m3 > 0:
        w = volume_m3 * density
        print(u"  [{0}] '{1}': вес по ОБЪЁМУ = {2} м3 x {3} кг/м3 = {4} кг".format(
            material_label, leaf_display, round(volume_m3, 6), density, round(w, 3)))
        return w
    dims = parse_dims(leaf_display)
    if len(dims) >= 1:
        t_mm = dims[0]
        w = area_m2 * (t_mm * 1e-3) * density
        print(u"  [{0}] '{1}': вес по ПЛОЩАДИ (объём недоступен) = {2} м2 x {3} мм x {4} кг/м3 = {5} кг".format(
            material_label, leaf_display, round(area_m2, 4), t_mm, density, round(w, 3)))
        return w
    print(u"Внимание: не удалось распознать толщину для '{0}'".format(leaf_display))
    return 0.0


def compute_weight_kg(tag, leaf_display, length_m, area_m2, volume_m3=0.0, is_stainless=False, obj_count=0):
    density = STAINLESS_DENSITY if is_stainless else STEEL_DENSITY

    if tag == "channel":
        w_per_m = MANUAL_WEIGHTS.get(leaf_display)
        if w_per_m is None:
            print(u"Внимание: нет веса на метр для швеллера '{0}' в MANUAL_WEIGHTS - "
                  u"впишите точное значение из сортамента (например с elsort.ru)".format(leaf_display))
            return 0.0
        return w_per_m * length_m

    if tag == "dt":
        w_per_m = MANUAL_WEIGHTS.get(leaf_display)
        if w_per_m is None:
            print(u"Внимание: нет веса на метр для '{0}' в MANUAL_WEIGHTS".format(leaf_display))
            return 0.0
        return w_per_m * length_m

    if tag == "t":
        w_per_m = MANUAL_WEIGHTS.get(leaf_display)
        if w_per_m is not None:
            print(u"[Т-диагностика] '{0}': вес по точной таблице MANUAL_WEIGHTS = {1} кг/м".format(leaf_display, w_per_m))
            return w_per_m * length_m
        dims = parse_dims(leaf_display)
        print(u"[Т-диагностика] слой='{0}' dims={1} length_m={2} нержавейка={3}".format(leaf_display, dims, round(length_m, 4), is_stainless))
        if len(dims) >= 3:
            a, b, t = dims[0], dims[1], dims[2]
            area_mm2 = 2.0 * t * (a + b - 2.0 * t)
            if area_mm2 > 0:
                w = area_mm2 * 1e-6 * length_m * density
                print(u"[Т-диагностика] '{0}': прямоуг. труба area_mm2={1} вес={2} кг".format(leaf_display, round(area_mm2, 2), round(w, 3)))
                return w
        elif len(dims) == 2:
            D, t = dims[0], dims[1]
            area_mm2 = math.pi / 4.0 * (D ** 2 - (D - 2 * t) ** 2)
            if area_mm2 > 0:
                w = area_mm2 * 1e-6 * length_m * density
                print(u"[Т-диагностика] '{0}': круглая труба area_mm2={1} вес={2} кг".format(leaf_display, round(area_mm2, 2), round(w, 3)))
                return w
        print(u"Внимание: не удалось распознать размеры трубы в '{0}' (dims={1})".format(leaf_display, dims))
        return 0.0

    if tag == "u":
        w_per_m = MANUAL_WEIGHTS.get(leaf_display)
        if w_per_m is not None:
            print(u"[У-диагностика] '{0}': вес по точной таблице MANUAL_WEIGHTS = {1} кг/м".format(leaf_display, w_per_m))
            return w_per_m * length_m
        dims = parse_dims(leaf_display)
        if len(dims) >= 3:
            a, b, t = dims[0], dims[1], dims[2]
            area_mm2 = t * (a + b - t)
            if area_mm2 > 0:
                return area_mm2 * 1e-6 * length_m * density
        elif len(dims) == 2:
            a, t = dims[0], dims[1]
            area_mm2 = (2 * a - t) * t
            if area_mm2 > 0:
                return area_mm2 * 1e-6 * length_m * density
        print(u"Внимание: не удалось распознать размеры уголка в '{0}'".format(leaf_display))
        return 0.0

    if tag == "proflist":
        if volume_m3 and volume_m3 > 0:
            w = volume_m3 * STEEL_DENSITY
            print(u"  [Пф-профлист] '{0}': вес по ОБЪЁМУ (реальная гофра) = {1} м3 x {2} кг/м3 = {3} кг".format(
                leaf_display, round(volume_m3, 6), STEEL_DENSITY, round(w, 3)))
            return w
        w_per_m2 = PROFLIST_WEIGHT_PER_M2.get(leaf_display)
        if w_per_m2 is not None:
            w = area_m2 * w_per_m2
            print(u"  [Пф-профлист] '{0}': объём недоступен, вес по таблице = {1} м2 x {2} кг/м2 = {3} кг".format(
                leaf_display, round(area_m2, 4), w_per_m2, round(w, 3)))
            return w
        dims = parse_dims(leaf_display)
        if len(dims) >= 1:
            t_mm = dims[0]
            w = area_m2 * (t_mm * 1e-3) * STEEL_DENSITY * PROFLIST_DEVELOP_COEF
            print(u"  [Пф-профлист] '{0}': объём и таблица недоступны, вес по формуле = {1} м2 x {2} мм x {3} кг/м3 x коэф.{4} = {5} кг".format(
                leaf_display, round(area_m2, 4), t_mm, STEEL_DENSITY, PROFLIST_DEVELOP_COEF, round(w, 3)))
            return w
        print(u"Внимание: для профлиста '{0}' нет ни объёма тела, ни записи в PROFLIST_WEIGHT_PER_M2, ни толщины в имени слоя".format(leaf_display))
        return 0.0

    if tag == "rod":
        dims = parse_dims(leaf_display)
        if len(dims) >= 2:
            a, b = dims[0], dims[1]
            area_mm2 = a * b
            if area_mm2 > 0:
                return area_mm2 * 1e-6 * length_m * density
        elif len(dims) == 1:
            D = dims[0]
            area_mm2 = math.pi / 4.0 * (D ** 2)
            if area_mm2 > 0:
                return area_mm2 * 1e-6 * length_m * density
        w_per_m = MANUAL_WEIGHTS.get(leaf_display)
        if w_per_m is None:
            print(u"Внимание: не удалось распознать размеры прута в '{0}'".format(leaf_display))
            return 0.0
        return w_per_m * length_m

    if tag == "p":
        w_per_m = MANUAL_WEIGHTS.get(leaf_display)
        if w_per_m is not None:
            return w_per_m * length_m
        dims = parse_dims(leaf_display)
        if len(dims) >= 2:
            b, t = dims[0], dims[1]
            area_mm2 = b * t
            return area_mm2 * 1e-6 * length_m * density
        print(u"Внимание: не удалось распознать размеры полосы в '{0}'".format(leaf_display))
        return 0.0

    if tag == "triplex":
        if volume_m3 and volume_m3 > 0:
            w = volume_m3 * GLASS_DENSITY
            print(u"  [Триплекс] '{0}': вес по ОБЪЁМУ = {1} м3 x {2} кг/м3 = {3} кг".format(
                leaf_display, round(volume_m3, 6), GLASS_DENSITY, round(w, 3)))
            return w
        dims = parse_dims(leaf_display)
        if dims:
            total_t_mm = sum(dims)  # напр. "6+6" -> 6+6=12 мм суммарной толщины стекла
            w = area_m2 * (total_t_mm * 1e-3) * GLASS_DENSITY
            print(u"  [Триплекс] '{0}': объём недоступен, вес по площади = {1} м2 x {2} мм x {3} кг/м3 = {4} кг".format(
                leaf_display, round(area_m2, 4), total_t_mm, GLASS_DENSITY, round(w, 3)))
            return w
        print(u"Внимание: не удалось распознать толщину триплекса в '{0}'".format(leaf_display))
        return 0.0

    if tag == "akp":
        return sheet_weight_kg(leaf_display, ACP_DENSITY, volume_m3, area_m2, u"АКП-композит")

    if tag == "mp":
        return sheet_weight_kg(leaf_display, POLYCARBONATE_DENSITY, volume_m3, area_m2, u"Мп-поликарбонат")

    if tag == "l":
        return sheet_weight_kg(leaf_display, density, volume_m3, area_m2, u"Л-лист")

    if tag == "b":
        if volume_m3 and volume_m3 > 0:
            w = volume_m3 * CONCRETE_DENSITY
            print(u"  [Б-бетон] '{0}': вес = {1} м3 x {2} кг/м3 = {3} кг".format(
                leaf_display, round(volume_m3, 6), CONCRETE_DENSITY, round(w, 3)))
            return w
        print(u"Внимание: не найден объём тела для бетона '{0}' - объект должен быть твёрдотельным".format(leaf_display))
        return 0.0

    if tag in ("bolt", "washer", "nut"):
        label = {"bolt": u"Болт", "washer": u"Шайба", "nut": u"Гайка"}[tag]
        if volume_m3 and volume_m3 > 0:
            w = volume_m3 * STEEL_DENSITY
            print(u"  [{0}-крепёж] '{1}': вес по ОБЪЁМУ = {2} м3 x {3} кг/м3 = {4} кг".format(
                label, leaf_display, round(volume_m3, 6), STEEL_DENSITY, round(w, 3)))
            return w
        w_per_piece = FASTENER_WEIGHT_PER_PIECE.get(leaf_display)
        if w_per_piece is not None and obj_count:
            w = w_per_piece * obj_count
            print(u"  [{0}-крепёж] '{1}': объём недоступен, вес по таблице = {2} кг/шт x {3} шт = {4} кг".format(
                label, leaf_display, w_per_piece, obj_count, round(w, 3)))
            return w
        print(u"Внимание: для крепежа '{0}' нет ни объёма тела, ни записи в FASTENER_WEIGHT_PER_PIECE".format(leaf_display))
        return 0.0

    return 0.0


WEIGHTED_TAGS = set(["t", "u", "p", "rod", "proflist", "dt", "channel", "l", "mp", "akp", "b", "triplex", "bolt", "washer", "nut"])
SHEET_TAGS = set(["l", "mp", "akp"])

TAG_TO_CATEGORY = {
    "akp": u"akp",
    "mp": u"mp",
    "sl": u"sl",
    "b": u"beton",
    "d": u"board",
    "triplex": u"triplex",
    "bolt": u"fasteners",
    "washer": u"fasteners",
    "nut": u"fasteners",
}

# Порядок блоков в таблице: металл -> нержавейка -> доска -> АКП -> Мп -> триплекс -> Сл -> бетон -> крепёж ->
# нераспознанные слои (всегда последним блоком - см. "unknown" ниже)
CATEGORY_ORDER = [u"main", u"stainless", u"board", u"akp", u"mp", u"triplex", u"sl", u"beton", u"fasteners", u"unknown"]


UNIT_TO_METERS = {
    "microns": 0.000001,
    "millimeters": 0.001,
    "centimeters": 0.01,
    "meters": 1.0,
    "kilometers": 1000.0,
    "microinches": 0.0000000254,
    "mils": 0.0000254,
    "inches": 0.0254,
    "feet": 0.3048,
    "miles": 1609.344,
}


def get_scale_to_meters():
    unit_name = rs.UnitSystemName(True, False, False, False).strip().lower()
    if unit_name in UNIT_TO_METERS:
        return UNIT_TO_METERS[unit_name]
    print(u"Внимание: не распознана единица измерения '{0}', принимаю 1 (метры)".format(unit_name))
    return 1.0


try:
    _TEXT_TYPES = (str, unicode)  # noqa: F821 - Python 2 (IronPython) движок Rhino
except NameError:
    _TEXT_TYPES = (str,)  # Python 3


def _excel_col_letter(col):
    letters = u""
    while col > 0:
        col, rem = divmod(col - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _make_backup_copy(path):
    """Резервная копия файла РЯДОМ с ним, с меткой времени в имени - чистая
    подстраховка перед правкой в самой книге через COM (см.
    merge_into_daily_workbook): книга правится НА МЕСТЕ, а не сохраняется
    отдельным файлом (так решил пользователь), поэтому одноразовая копия
    "на всякий случай" - единственная защита от испорченной книги. Делается
    только для УЖЕ СУЩЕСТВОВАВШЕГО дневного расчёта - для только что
    созданной копии шаблона это не нужно (она и так одноразовая копия)."""
    base, ext = os.path.splitext(path)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = u"{0}.backup_{1}{2}".format(base, stamp, ext)
    shutil.copy2(path, backup_path)
    return backup_path


def _excel_color(r, g, b):
    return r + (g * 256) + (b * 65536)


DAILY_FILE_PREFIX = u"Таблица расчёта_"
DAILY_FILE_DATE_FMT = "%d.%m.%Y"


def resolve_daily_workbook_path(work_folder):
    """Путь к сегодняшнему расчёту в work_folder - "<DAILY_FILE_PREFIX><ДД.ММ.ГГГГ>.xlsx".
    Если такой файл уже есть - возвращает его (False = не создавали заново).
    Если нет - ищет в той же папке файл-ШАБЛОН (имя содержит "ШАБЛОН",
    без учёта регистра) и делает с него копию под сегодняшним именем
    (True = создали). Кидает Exception с понятным текстом, если ни того,
    ни другого нет."""
    today_str = datetime.datetime.now().strftime(DAILY_FILE_DATE_FMT)
    daily_name = u"{0}{1}.xlsx".format(DAILY_FILE_PREFIX, today_str)
    daily_path = os.path.join(work_folder, daily_name)
    if os.path.isfile(daily_path):
        return daily_path, False

    template_path = None
    try:
        for fname in os.listdir(work_folder):
            if fname.startswith(u"~$"):
                continue  # временный файл-замок открытого в Excel документа
            if fname.lower().endswith(u".xlsx") and u"ШАБЛОН" in fname.upper():
                template_path = os.path.join(work_folder, fname)
                break
    except Exception as ex:
        raise Exception(u"не удалось прочитать папку '{0}': {1}".format(work_folder, ex))

    if template_path is None:
        raise Exception(
            u"в папке '{0}' нет ни сегодняшнего расчёта ('{1}'), ни файла-шаблона (имя должно "
            u"содержать 'ШАБЛОН') - положите шаблон в эту папку или выберите папку, где он "
            u"лежит".format(work_folder, daily_name))

    shutil.copy2(template_path, daily_path)
    return daily_path, True


def _insert_table_row_at_top(ws, tbl):
    """НАСТОЯЩАЯ вставка строки в Excel (Rows(...).Insert) СРАЗУ ПОД
    заголовком таблицы tbl - новые товары должны появляться СВЕРХУ (так
    решил пользователь), а не снизу перед строкой "Итого". Сам Excel при
    этом сдвигает вниз ВСЕ существующие строки (в т.ч. пустые заготовки-
    шаблоны без данных, если такие ещё остались) и строку "Итого" вместе с
    ними - и пересчитывает/поправляет ВСЕ формулы во всей книге, которые
    ссылались на сдвинутые строки, а не только в заранее известном блоке
    (в отличие от ручного сдвига текстом, как в merge_specs_to_business.py/
    openpyxl). Код НЕ протестирован живым Excel (см. докстринг merge_into_
    daily_workbook). Возвращает (new_row, template_row) - новая (свободная,
    самая верхняя) строка для товара и строка-образец форматирования/формул
    (последняя строка таблицы ДО вставки, после сдвига - может быть как
    настоящим товаром, так и просто пустой заготовкой с уже готовыми
    формулами "Итого X", это неважно для копирования; None, если у таблицы
    вообще нет ни одной строки между заголовком и "Итого" - тогда копировать
    образец не с чего)."""
    xlShiftDown = -4121
    header_row = tbl.HeaderRowRange.Row
    first_col = tbl.Range.Column
    last_col = first_col + tbl.Range.Columns.Count - 1
    has_totals = bool(tbl.ShowTotals)

    if has_totals:
        totals_row = tbl.TotalsRowRange.Row
        data_last_row = totals_row - 1
    else:
        totals_row = None
        data_last_row = tbl.Range.Row + tbl.Range.Rows.Count - 1

    top_row = header_row + 1
    template_row_before = data_last_row if data_last_row >= top_row else None

    ws.Rows(top_row).Insert(xlShiftDown)
    new_row = top_row
    template_row = (template_row_before + 1) if template_row_before is not None else None

    if has_totals:
        new_totals_row = totals_row + 1
        new_range = ws.Range(ws.Cells(header_row, first_col), ws.Cells(new_totals_row, last_col))
    else:
        new_data_last_row = data_last_row + 1
        new_range = ws.Range(ws.Cells(header_row, first_col), ws.Cells(new_data_last_row, last_col))
    tbl.Resize(new_range)

    return new_row, template_row


def _ensure_summary_material(daily_wb, material_name, unit, tag, report):
    """Если material_name уже есть в SUMMARY_SHEET_NAME (по точному
    совпадению названия) - ничего не делает. Если нет - дописывает новую
    строку (категория по tag_summary_category(tag), название, единица
    измерения) через ListRows.Add() - таблица "Материалы" не хранит
    заранее пронумерованные пустые строки (в отличие от старой "Таблица54"
    - это и была одна из причин, почему в неё было "неудобно добавлять"),
    поэтому строка добавляется НАСТОЯЩИМ добавлением строки в Excel-таблицу:
    Excel сам протягивает в неё формулу колонки "№" (=ROW()-1) и формат
    строки. ЦЕНУ оставляет пустой и красит ячейку в MISSING_PRICE_FILL_RGB -
    сигнал "впишите вручную" (это же поймает и условное форматирование листа
    на будущее, если кто-то потом сотрёт цену). Ошибки здесь НЕ прерывают
    перенос в БазаДанных3 (это вспомогательный, а не основной шаг) - только
    сообщение в report."""
    try:
        sm_ws = None
        for i in range(1, daily_wb.Worksheets.Count + 1):
            if daily_wb.Worksheets(i).Name == SUMMARY_SHEET_NAME:
                sm_ws = daily_wb.Worksheets(i)
                break
        if sm_ws is None:
            report.append(u"  ВНИМАНИЕ: в дневном расчёте нет листа '{0}' - '{1}' туда не добавлен".format(
                SUMMARY_SHEET_NAME, material_name))
            return
        try:
            tbl = sm_ws.ListObjects(SUMMARY_TABLE_NAME)
        except Exception:
            tbl = None
        if tbl is None:
            report.append(u"  ВНИМАНИЕ: на листе '{0}' нет таблицы '{1}' - '{2}' туда не добавлен".format(
                SUMMARY_SHEET_NAME, SUMMARY_TABLE_NAME, material_name))
            return

        first_row = tbl.Range.Row + 1  # первая строка ПОСЛЕ заголовка таблицы
        last_row = tbl.Range.Row + tbl.Range.Rows.Count - 1
        first_col = tbl.Range.Column
        name_col = first_col + SUMMARY_NAME_COL - 1

        for r in range(first_row, last_row + 1):
            v = sm_ws.Cells(r, name_col).Value2
            if isinstance(v, _TEXT_TYPES) and v.strip() == material_name:
                return  # уже есть - ничего делать не нужно

        new_list_row = tbl.ListRows.Add()
        target_row = new_list_row.Range.Row

        category_col = first_col + SUMMARY_CATEGORY_COL - 1
        unit_col = first_col + SUMMARY_UNIT_COL - 1
        price_col = first_col + SUMMARY_PRICE_COL - 1

        sm_ws.Cells(target_row, category_col).Value2 = tag_summary_category(tag)
        sm_ws.Cells(target_row, name_col).Value2 = material_name
        sm_ws.Cells(target_row, unit_col).Value2 = unit
        sm_ws.Cells(target_row, price_col).Interior.Color = _excel_color(*MISSING_PRICE_FILL_RGB)
        report.append(u"  (в '{0}' добавлена строка {1}: '{2}' [{3}] - ЦЕНА НЕ ЗАПОЛНЕНА, "
                       u"ячейка подсвечена)".format(SUMMARY_SHEET_NAME, target_row, material_name, unit))
    except Exception as ex:
        report.append(u"  ВНИМАНИЕ: не удалось проверить/добавить '{0}' в '{1}': {2}".format(
            material_name, SUMMARY_SHEET_NAME, ex))


def merge_into_daily_workbook(excel, daily_path, spec_wb, code, title, qty, dims,
                               category_row_info, main_l_thickness_rows,
                               sheet_thickness_rows, board_rows, triplex_rows,
                               summary_by_key, report):
    """Встраивает лист спецификации (spec_wb, уже открыт этим же export_to_
    excel.py) как отдельный лист "<code>-Спецификация" в дневной расчёт
    daily_path, и дописывает НОВУЮ СТРОКУ товара в BUSINESS_TABLE_NAME - но,
    В ОТЛИЧИЕ от прежней версии (см. историю коммитов), не готовыми числами,
    а ФОРМУЛАМИ, которые ссылаются на конкретные ячейки только что
    встроенного листа спецификации (например "='ВПСД-1.1-Спецификация'!L14").
    Так бизнес-таблица остаётся "живой" - поправишь строку в спецификации,
    пересчитается и здесь, без повторного переноса.

    Правит книгу НА МЕСТЕ (открывает daily_path и пишет прямо в него), но
    НЕ сохраняет её сама - книга остаётся открытой в Excel, чтобы человек
    проверил новую строку и сохранил сам (Ctrl+S).

    Какие материалы переносятся:
      - "Металл СТ3"  - объединённый вес ВСЕГО металла главного блока
        (профили/двутавр/швеллер/профлист по факту + лист по реальным
        закупаемым заготовкам) - см. доп. колонку L, которую main() пишет
        в строки ИТОГО/ИТОГО+10% блока "main".
      - "ВБЛ (архитектурный бетон)" - вес блока "beton", ИТОГО+10%.
      - АКП/поликарбонат - площадь листов (колонка J) блока akp/mp,
        ИТОГО+10% - ТОЛЬКО если в блоке одна толщина (если смешаны разные
        толщины АКП/поликарбоната в одной модели - пропускается, впишите
        вручную, автоматически такое не разделить).
      - "Лазерная резка N,0 мм" - для каждой отдельной толщины листового
        металла - ПРЯМАЯ ссылка на резку КОНКРЕТНОЙ строки этой толщины
        (не сумма блока - у каждой толщины своя строка).
    Что НЕ переносится (только отчёт): нержавейка (нет колонки "Металл
    нерж." в БазаДанных3), позиции блока "Нераспознано" (нет способа
    угадать, к какому материалу они относятся - остаются в самой
    спецификации, впишите нужное вручную при необходимости).

    Если materiалу, который скрипт собирается сослаться, ещё нет в листе
    "сводная материалов" - строка туда добавляется автоматически (название
    + единица измерения), ЦЕНА остаётся пустой и подсвечивается - см.
    _ensure_summary_material.

    Возвращает True/False (успех). report - список строк для печати в
    консоль Rhino. КОД НЕ ПРОВЕРЕН живым Excel (в среде разработки нет
    Windows/Excel/Rhino) - проверьте результат внимательно при первом
    использовании."""
    xlPasteFormats = -4122

    sheet_tab_name = u"{0}-Спецификация".format(code)
    if len(sheet_tab_name) > 31:
        report.append(u"ОШИБКА: имя листа '{0}' длиннее 31 символа (ограничение Excel) - "
                       u"сократите код товара".format(sheet_tab_name))
        return False

    daily_wb = None
    try:
        for i in range(1, excel.Workbooks.Count + 1):
            candidate = excel.Workbooks(i)
            try:
                same = os.path.normcase(os.path.abspath(candidate.FullName)) == os.path.normcase(os.path.abspath(daily_path))
            except Exception:
                same = False
            if same:
                daily_wb = candidate
                report.append(u"  (дневной расчёт уже был открыт в Excel - использую эту же книгу)")
                break
        if daily_wb is None:
            daily_wb = excel.Workbooks.Open(daily_path)
    except Exception as ex:
        report.append(u"ОШИБКА: не удалось открыть '{0}': {1}".format(daily_path, ex))
        return False

    try:
        for i in range(1, daily_wb.Worksheets.Count + 1):
            if daily_wb.Worksheets(i).Name == sheet_tab_name:
                report.append(
                    u"ОШИБКА: лист '{0}' уже есть в дневном расчёте - похоже, эта модель уже "
                    u"переносилась сегодня. Если нужно перенести заново - удалите старый лист и "
                    u"соответствующую строку в {1} вручную, либо смените код товара.".format(
                        sheet_tab_name, BUSINESS_TABLE_NAME))
                return False

        # Копируем БЕЗ именованного аргумента After= - на некоторых конфигурациях
        # COM-биндинга этот именованный параметр не долетает до Excel (проверено
        # на реальном запуске: лист встаёт ПЕРЕД исходным "Спецификация", а не
        # после последнего листа книги - штатное поведение Worksheet.Copy() без
        # аргументов вообще, Before и After оба не заданы). Поэтому позицию не
        # предполагаем - находим новый лист СРАВНЕНИЕМ списка имён до/после
        # копирования (единственное имя, которого не было раньше - оно и есть
        # свежая копия, независимо от того, куда Excel её фактически вставил и
        # как сам её назвал при коллизии имён с уже существующим "Спецификация"
        # в дневном расчёте).
        names_before = set(daily_wb.Worksheets(i).Name for i in range(1, daily_wb.Worksheets.Count + 1))
        spec_sheet_src = spec_wb.Worksheets(u"Спецификация")
        spec_sheet_src.Copy()
        names_after = [daily_wb.Worksheets(i).Name for i in range(1, daily_wb.Worksheets.Count + 1)]
        new_names = [n for n in names_after if n not in names_before]
        if len(new_names) != 1:
            report.append(u"ОШИБКА: не удалось однозначно определить только что скопированный лист "
                           u"(новых имён после копирования: {0}) - перенос отменён, ничего не "
                           u"переименовано и не записано".format(new_names))
            return False
        copied_sheet = daily_wb.Worksheets(new_names[0])

        # Проверка на всякий случай: свежая копия обязана начинаться с той же
        # шапки, что пишет main() (столбец A, строка 1 = "№.") - если это не
        # так, скопировался НЕ тот лист (например лист-заглушка "Спецификация"
        # из самого шаблона, а не реальная спецификация) - лучше явная ошибка
        # здесь, чем формулы в БазаДанных3, тихо ссылающиеся на чужие данные.
        first_cell = copied_sheet.Cells(1, 1).Value2
        if not (isinstance(first_cell, _TEXT_TYPES) and first_cell.strip() == u"№"):
            report.append(
                u"ОШИБКА: скопированный лист не похож на спецификацию (ячейка A1 = {0!r}, "
                u"ожидалось '№') - похоже, скопировался не тот лист. Перенос отменён, "
                u"лист-копия оставлен в книге как есть для разбора (не переименован, не "
                u"удалён) - откройте книгу и проверьте, что там оказалось.".format(first_cell))
            return False

        copied_sheet.Name = sheet_tab_name

        biz_ws = None
        for i in range(1, daily_wb.Worksheets.Count + 1):
            if daily_wb.Worksheets(i).Name == BUSINESS_SHEET_NAME:
                biz_ws = daily_wb.Worksheets(i)
                break
        if biz_ws is None:
            report.append(u"ОШИБКА: в дневном расчёте нет листа '{0}'".format(BUSINESS_SHEET_NAME))
            return False

        try:
            tbl = biz_ws.ListObjects(BUSINESS_TABLE_NAME)
        except Exception:
            tbl = None
        if tbl is None:
            report.append(u"ОШИБКА: на листе '{0}' нет таблицы '{1}'".format(BUSINESS_SHEET_NAME, BUSINESS_TABLE_NAME))
            return False

        new_row, template_row = _insert_table_row_at_top(biz_ws, tbl)
        if template_row is None:
            report.append(u"ОШИБКА: в таблице '{0}' нет ни одной строки между заголовком и "
                           u"'Итого' - не с чего скопировать формулы/оформление для новой строки. "
                           u"Добавьте хотя бы одну строку (пусть даже пустую) в шаблон.".format(
                               BUSINESS_TABLE_NAME))
            return False

        biz_ws.Rows(template_row).Copy()
        biz_ws.Rows(new_row).PasteSpecial(Paste=xlPasteFormats)
        excel.CutCopyMode = False

        first_col = tbl.Range.Column
        last_col = first_col + tbl.Range.Columns.Count - 1

        biz_ws.Cells(new_row, first_col).Value2 = u"{0}-{1}".format(code, title)
        biz_ws.Cells(new_row, first_col + 1).Value2 = qty
        if dims:
            biz_ws.Cells(new_row, first_col + 2).Value2 = dims

        header_texts = []
        for c in range(first_col, last_col + 1):
            v = biz_ws.Cells(BUSINESS_MATERIAL_LABEL_ROW, c).Value2
            if isinstance(v, _TEXT_TYPES):
                header_texts.append((c, v.strip()))

        filled_cols = set([first_col, first_col + 1, first_col + 2])
        sheet_ref_prefix = u"'{0}'!".format(sheet_tab_name)

        def link_exact(material_name, cell_ref, unit, tag, note):
            col = None
            for c, txt in header_texts:
                if txt == material_name:
                    col = c
                    break
            _ensure_summary_material(daily_wb, material_name, unit, tag, report)
            if col is None:
                report.append(u"  - пропущено: '{0}' - в {1} нет такой колонки, впишите вручную "
                               u"({2})".format(material_name, BUSINESS_TABLE_NAME, note))
                return
            biz_ws.Cells(new_row, col).Formula = u"={0}{1}".format(sheet_ref_prefix, cell_ref)
            filled_cols.add(col)
            report.append(u"  + '{0}' -> {1}{2} ({3})".format(material_name, sheet_ref_prefix, cell_ref, note))

        # --- Металл СТ3 (главный блок) ---
        main_info = category_row_info.get(u"main")
        if main_info is not None:
            if main_l_thickness_rows:
                link_exact(u"Металл СТ3", u"L{0}".format(main_info[u"itogo10"]), u"кг", u"t",
                           u"главный блок, объединённый вес профилей+листов ИТОГО+10%")
            else:
                link_exact(u"Металл СТ3", u"C{0}".format(main_info[u"itogo10"]), u"кг", u"t",
                           u"главный блок, вес ИТОГО+10%")

        # --- Бетон ---
        beton_info = category_row_info.get(u"beton")
        if beton_info is not None and u"beton" in CATEGORY_LINK_MAP:
            mat_name, col_letter = CATEGORY_LINK_MAP[u"beton"]
            link_exact(mat_name, u"{0}{1}".format(col_letter, beton_info[u"itogo10"]), u"кг", u"beton",
                       u"бетон, вес ИТОГО+10%")

        # --- Нержавейка (блок "stainless" - т/у/п/rod/l с меткой "Н") ---
        stainless_info = category_row_info.get(u"stainless")
        if stainless_info is not None and u"stainless" in CATEGORY_LINK_MAP:
            mat_name, col_letter = CATEGORY_LINK_MAP[u"stainless"]
            link_exact(mat_name, u"{0}{1}".format(col_letter, stainless_info[u"itogo10"]), u"кг", u"stainless",
                       u"нержавейка, вес ИТОГО+10%")

        # --- Крепёж (болт+шайба+гайка вместе - один блок "fasteners") ---
        fasteners_info = category_row_info.get(u"fasteners")
        if fasteners_info is not None and u"fasteners" in CATEGORY_LINK_MAP:
            mat_name, col_letter = CATEGORY_LINK_MAP[u"fasteners"]
            link_exact(mat_name, u"{0}{1}".format(col_letter, fasteners_info[u"itogo10"]), u"кг", u"fasteners",
                       u"крепёж (болт+шайба+гайка), вес ИТОГО+10%")

        # --- Светодиодная лента (тег "sl") - по суммарной длине блока,
        # колонка ищется по ключевым словам (единого названия нет) ---
        sl_info = category_row_info.get(u"sl")
        if sl_info is not None:
            sl_col = find_column_by_keyword(header_texts, LED_KEYWORDS)
            sl_name = None
            for c, txt in header_texts:
                if c == sl_col:
                    sl_name = txt
                    break
            if sl_name is None:
                report.append(u"  - пропущено: светодиодная лента - в {0} нет колонки с ключевым "
                               u"словом из {1}, впишите вручную".format(BUSINESS_TABLE_NAME, LED_KEYWORDS))
            else:
                link_exact(sl_name, u"E{0}".format(sl_info[u"itogo10"]), u"м.п.", u"sl",
                           u"светодиодная лента, длина ИТОГО+10%")

        # --- Покраска - по умолчанию красится вся площадь металла главного
        # блока (та же площадь, что и у "Металл СТ3"); если у заказчика
        # несколько вариантов покраски (2 слоя/3 слоя и т.п.) - берём ПЕРВЫЙ
        # найденный как вариант "по умолчанию", остальные остаются для
        # ручного выбора на случай, если конкретному товару нужен другой. ---
        if main_info is not None:
            paint_col = find_column_by_keyword(header_texts, PAINT_KEYWORDS)
            paint_name = None
            for c, txt in header_texts:
                if c == paint_col:
                    paint_name = txt
                    break
            if paint_name is None:
                report.append(u"  - пропущено: покраска - в {0} нет колонки с ключевым словом из "
                               u"{1}, впишите вручную".format(BUSINESS_TABLE_NAME, PAINT_KEYWORDS))
            else:
                link_exact(paint_name, u"D{0}".format(main_info[u"itogo10"]), u"м2", u"paint",
                           u"покраска = площадь металла главного блока ИТОГО+10% (вариант по "
                           u"умолчанию - если нужен другой вид покраски, впишите его вручную)")

        # --- Обработка/пропитка дерева - по суммарной длине ВСЕХ досок/
        # брусьев блока "board" (толщина/порода тут не важны - обработка
        # обычно тарифицируется одинаково независимо от сечения) ---
        board_info = category_row_info.get(u"board")
        if board_info is not None:
            treat_col = find_column_by_keyword(header_texts, TREATMENT_KEYWORDS)
            treat_name = None
            for c, txt in header_texts:
                if c == treat_col:
                    treat_name = txt
                    break
            if treat_name is None:
                report.append(u"  - пропущено: обработка дерева - в {0} нет колонки с ключевым "
                               u"словом из {1}, впишите вручную".format(BUSINESS_TABLE_NAME, TREATMENT_KEYWORDS))
            else:
                link_exact(treat_name, u"E{0}".format(board_info[u"itogo10"]), u"м.п.", u"treatment",
                           u"обработка = суммарная длина досок/брусьев ИТОГО+10%")

        # --- Брус/Доска по сечению - каждый отдельный размер ищет СВОЮ
        # колонку (в отличие от АКП/Мп, для дерева обычно на каждый размер
        # уже есть отдельная колонка - можно не ограничиваться "одним
        # сечением на модель"). Несколько досок одного сечения - длины
        # складываются через SUM. ---
        board_by_dims = {}
        for row_num, first_word, w_mm, h_mm in board_rows:
            board_by_dims.setdefault((first_word, w_mm, h_mm), []).append(row_num)
        for (first_word, w_mm, h_mm), row_nums in sorted(board_by_dims.items()):
            col = find_column_by_prefix_and_dims(header_texts, first_word, w_mm, h_mm)
            material_name = None
            for c, txt in header_texts:
                if c == col:
                    material_name = txt
                    break
            note = u"{0} {1}x{2} мм, длина, {3} стро{4}".format(
                first_word, w_mm, h_mm, len(row_nums), u"ка" if len(row_nums) == 1 else u"ки")
            canon_name = material_name or u"{0} {1}x{2} мм".format(first_word, w_mm, h_mm)
            _ensure_summary_material(daily_wb, canon_name, u"м.п.", u"d", report)
            if col is None:
                report.append(u"  - пропущено: '{0}' - в {1} нет колонки под это сечение, впишите "
                               u"вручную ({2})".format(canon_name, BUSINESS_TABLE_NAME, note))
                continue
            if len(row_nums) == 1:
                formula = u"={0}E{1}".format(sheet_ref_prefix, row_nums[0])
            else:
                formula = u"=SUM({0})".format(
                    u",".join(u"{0}E{1}".format(sheet_ref_prefix, r) for r in row_nums))
            biz_ws.Cells(new_row, col).Formula = formula
            filled_cols.add(col)
            report.append(u"  + '{0}' -> {1} ({2})".format(material_name, formula, note))

        # --- Триплекс по суммарной толщине ("6+6" -> 12мм) - площадь листа ---
        triplex_info = category_row_info.get(u"triplex")
        if triplex_info is not None:
            triplex_by_thickness = {}
            for row_num, total_mm in triplex_rows:
                if total_mm is None:
                    continue
                triplex_by_thickness.setdefault(total_mm, []).append(row_num)
            for total_mm, row_nums in sorted(triplex_by_thickness.items()):
                col = find_triplex_column(header_texts, total_mm)
                material_name = None
                for c, txt in header_texts:
                    if c == col:
                        material_name = txt
                        break
                note = u"суммарная толщина {0}мм, площадь, {1} стро{2}".format(
                    total_mm, len(row_nums), u"ка" if len(row_nums) == 1 else u"ки")
                canon_name = material_name or u"{0} {1}мм".format(TRIPLEX_PREFIX, int(total_mm))
                _ensure_summary_material(daily_wb, canon_name, u"м2", u"triplex", report)
                if col is None:
                    report.append(u"  - пропущено: '{0}' - в {1} нет колонки под эту толщину, "
                                   u"впишите вручную ({2})".format(canon_name, BUSINESS_TABLE_NAME, note))
                    continue
                if len(row_nums) == 1:
                    formula = u"={0}D{1}".format(sheet_ref_prefix, row_nums[0])
                else:
                    formula = u"=SUM({0})".format(
                        u",".join(u"{0}D{1}".format(sheet_ref_prefix, r) for r in row_nums))
                biz_ws.Cells(new_row, col).Formula = formula
                filled_cols.add(col)
                report.append(u"  + '{0}' -> {1} ({2})".format(material_name, formula, note))

        # --- АКП / поликарбонат - только если в блоке ОДНА толщина ---
        for cat, prefix in ((u"akp", u"АКП"), (u"mp", u"Поликарбонат монолитный")):
            info = category_row_info.get(cat)
            rows = sheet_thickness_rows.get(cat) or []
            if info is None or not rows:
                continue
            thicknesses = sorted(set(t for _, t in rows if t is not None))
            if len(thicknesses) != 1:
                report.append(u"  - пропущено: в блоке '{0}' смешаны разные толщины ({1}) - "
                               u"автоматически не разделить, впишите вручную".format(
                                   cat, u", ".join(u"{0}".format(t) for t in thicknesses) or u"?"))
                continue
            thickness = thicknesses[0]
            col = find_column_by_prefix_and_thickness(header_texts, prefix, thickness)
            material_name = None
            for c, txt in header_texts:
                if c == col:
                    material_name = txt
                    break
            canon_name = material_name or sheet_material_name(cat, thickness)
            _ensure_summary_material(daily_wb, canon_name, u"м2", cat, report)
            if col is None:
                report.append(u"  - пропущено: '{0}' - в {1} нет колонки под эту толщину, впишите "
                               u"вручную".format(canon_name, BUSINESS_TABLE_NAME))
                continue
            biz_ws.Cells(new_row, col).Formula = u"={0}J{1}".format(sheet_ref_prefix, info[u"itogo10"])
            filled_cols.add(col)
            report.append(u"  + '{0}' -> {1}J{2} ({3}, площадь листов ИТОГО+10%)".format(
                material_name, sheet_ref_prefix, info[u"itogo10"], cat))

        # --- Лазерная резка по толщине листа - ссылка на резку КОНКРЕТНЫХ
        # строк этой толщины (не на сумму всего блока - у каждой толщины
        # свой набор строк). Обычно на толщину приходится одна строка
        # (=прямая ссылка), но если в модели несколько слоёв одной толщины
        # (несколько строк "Л N") - складываем их резку через SUM с
        # перечислением конкретных ячеек, а не берём только первую.
        rows_by_thickness = {}
        for row_num, thickness in main_l_thickness_rows:
            if thickness is None:
                continue
            rows_by_thickness.setdefault(thickness, []).append(row_num)
        for thickness in sorted(rows_by_thickness):
            row_nums = rows_by_thickness[thickness]
            laser_name = laser_cut_material_name(thickness)
            note = u"резка листа {0}мм, {1} стро{2}".format(
                thickness, len(row_nums), u"ка" if len(row_nums) == 1 else u"ки")
            if len(row_nums) == 1:
                formula = u"={0}F{1}".format(sheet_ref_prefix, row_nums[0])
            else:
                formula = u"=SUM({0})".format(
                    u",".join(u"{0}F{1}".format(sheet_ref_prefix, r) for r in row_nums))

            col = None
            for c, txt in header_texts:
                if txt == laser_name:
                    col = c
                    break
            _ensure_summary_material(daily_wb, laser_name, u"м/пог", u"laser", report)
            if col is None:
                report.append(u"  - пропущено: '{0}' - в {1} нет такой колонки, впишите вручную "
                               u"({2})".format(laser_name, BUSINESS_TABLE_NAME, note))
                continue
            biz_ws.Cells(new_row, col).Formula = formula
            filled_cols.add(col)
            report.append(u"  + '{0}' -> {1} ({2})".format(laser_name, formula, note))

        # --- Отчёт по тому, что НЕ переносится ---
        for (tag, is_stainless), entry in summary_by_key.items():
            if is_stainless and tag in ("t", "u", "p", "rod", "l"):
                w = entry.get(u"weight_kg", 0.0)
                report.append(u"  - НЕ перенесено: нержавейка тег='{0}' вес={1:.2f} кг - в {2} нет "
                               u"колонки 'Металл нерж.', впишите вручную".format(tag, w, BUSINESS_TABLE_NAME))
            elif tag == u"unknown" and entry.get(u"layers"):
                report.append(u"  - НЕ перенесено (блок 'Нераспознано', нет способа сопоставить "
                               u"автоматически): {0}".format(u", ".join(entry[u"layers"])))

        scan_bound = last_col + 20
        template_last_col = first_col + 2
        for c in range(first_col, scan_bound + 1):
            v = biz_ws.Cells(template_row, c).Value2
            if v not in (None, u""):
                template_last_col = c

        manual_input_cols = []
        for col in range(first_col + 3, template_last_col + 1):
            if col in filled_cols:
                continue
            template_formula = biz_ws.Cells(template_row, col).Formula
            template_value = biz_ws.Cells(template_row, col).Value2

            if isinstance(template_formula, _TEXT_TYPES) and template_formula.startswith(u"="):
                if BUSINESS_TABLE_NAME + u"[" in template_formula:
                    new_formula = adjust_bare_row_refs(template_formula, template_row, new_row)
                    biz_ws.Cells(new_row, col).Formula = new_formula
                else:
                    header_text = biz_ws.Cells(BUSINESS_MATERIAL_LABEL_ROW, col).Value2
                    manual_input_cols.append(header_text if header_text else _excel_col_letter(col))
            elif template_value not in (None, u"") and col <= last_col:
                header_text = biz_ws.Cells(BUSINESS_MATERIAL_LABEL_ROW, col).Value2
                manual_input_cols.append(header_text if header_text else _excel_col_letter(col))

        if manual_input_cols:
            report.append(u"  (!) требуют ручного заполнения для '{0}-{1}': {2}".format(
                code, title, u"; ".join(u"{0}".format(h) for h in manual_input_cols)))

        report.append(u"  -> лист '{0}' встроен, строка {1} записана в {2} (книга ОТКРЫТА, но НЕ "
                       u"сохранена - проверьте и сохраните вручную, Ctrl+S)".format(
                           sheet_tab_name, new_row, BUSINESS_TABLE_NAME))
        return True

    except Exception as ex:
        report.append(u"ОШИБКА при переносе в дневной расчёт: {0}".format(ex))
        return False


def main():
    scale_len = get_scale_to_meters()
    print(u"Единицы модели -> метры: коэффициент {0}".format(scale_len))

    layer_names = rs.LayerNames()
    if not layer_names:
        print(u"В документе нет слоёв.")
        return

    rows_by_cat = {}
    for cat in CATEGORY_ORDER:
        rows_by_cat[cat] = []

    # Сводка по тегам (не по отдельным слоям) - для merge_specs_to_business.py,
    # который переносит итоги из НЕСКОЛЬКИХ моделей в бизнес-таблицу
    # (БазаДанных3 в _______12.08.xlsx). В отличие от rows_by_cat (для
    # отображения в самой спецификации, сгруппировано по категориям
    # заливки), здесь группировка по (tag, is_stainless) - именно этот
    # разрез нужен merge-скрипту, чтобы не путать, например, вес трубы
    # (тег "t", должен уйти в "Металл СТ3") с весом профлиста (тег
    # "proflist", уходит в отдельный "Профлист..." - но профлист не
    # умеет считать кол-во листов, поэтому в бизнес-таблицу не
    # переносится, а метка "unknown" нужна, чтобы предупредить
    # пользователя о нераспознанных слоях в этой же сводке.
    summary_by_key = {}

    print(u"Всего слоёв в документе: {0}".format(len(layer_names)))
    for n in layer_names:
        print(u"  найден слой: '{0}'".format(n))

    for full_name in layer_names:
        if full_name == RESULT_LAYER_ROOT or full_name.startswith(RESULT_LAYER_ROOT + u"::"):
            # Служебный слой раскладки/развёртки от unroll_nest.py (например
            # "Раскрой::Лист 2") - не отдельная позиция состава, а развёрнутые
            # копии деталей исходного слоя "Лист 2" для раскроя. Без этой
            # проверки он классифицировался бы как ВТОРОЙ слой "Лист 2" (по
            # хвосту после "::") и задваивал бы позицию в ведомости.
            print(u"[пропущен - служебный слой раскроя unroll_nest.py] слой='{0}'".format(full_name))
            continue

        leaf_display = full_name.split("::")[-1].strip()

        if is_excluded(leaf_display):
            print(u"[пропущен - исключён] слой='{0}'".format(leaf_display))
            continue

        obj_ids = rs.ObjectsByLayer(full_name) or []
        if not obj_ids:
            print(u"[пропущен - нет объектов] слой='{0}' (полный путь: '{1}')".format(leaf_display, full_name))
            continue

        tag = classify_layer(leaf_display)
        is_stainless = tag in ("t", "u", "p", "rod", "l") and has_stainless_marker(leaf_display)
        is_sheet_tag = tag in SHEET_TAGS

        total_length_m = 0.0
        total_area_m2 = 0.0
        total_volume_m3 = 0.0
        laser_len_m = 0.0
        per_obj_lengths = []
        for obj_id in obj_ids:
            l = object_length_m(obj_id, scale_len)
            per_obj_lengths.append(l)
            total_length_m += l
            if is_sheet_tag:
                # площадь + резка за один проход по геометрии (largest face ищется один раз)
                area_m2, laser_m = sheet_area_and_laser_m(obj_id, scale_len)
                total_area_m2 += area_m2
                laser_len_m += laser_m
            else:
                total_area_m2 += object_area_m2(obj_id, scale_len)
            total_volume_m3 += object_volume_m3(obj_id, scale_len)

        if tag == "t" and per_obj_lengths:
            print(u"[Т-длины] слой='{0}' объектов={1} длина_мин={2} длина_макс={3} длина_средняя={4} сумма={5}".format(
                leaf_display, len(per_obj_lengths), round(min(per_obj_lengths), 4),
                round(max(per_obj_lengths), 4), round(sum(per_obj_lengths) / len(per_obj_lengths), 4),
                round(sum(per_obj_lengths), 4)))

        if tag == "t":
            outer_area = pipe_outer_area_m2(leaf_display, total_length_m)
            if outer_area is not None:
                total_area_m2 = outer_area
            else:
                print(u"Внимание: не удалось распознать размеры трубы '{0}' для наружной площади, "
                      u"использована площадь по геометрии (может включать внутреннюю часть)".format(leaf_display))

        if tag == "d":
            geom_area = total_area_m2
            b_area = board_area_m2(leaf_display, total_length_m)
            print(u"[Доска-диагностика] слой='{0}' dims_from_name={1} length_m={2} "
                  u"area_по_геометрии={3} area_по_формуле(периметр x длина)={4}".format(
                      leaf_display, parse_dims(leaf_display), round(total_length_m, 4),
                      round(geom_area, 4), round(b_area, 4) if b_area is not None else None))
            if b_area is not None:
                total_area_m2 = b_area
            else:
                print(u"Внимание: не удалось распознать размеры доски '{0}' для площади, "
                      u"использована площадь по геометрии (может быть неверной)".format(leaf_display))

        if tag == "proflist":
            geom_area = total_area_m2
            pf_area = proflist_area_m2(leaf_display, total_length_m)
            print(u"[Пф-площадь] слой='{0}' length_m={1} area_по_геометрии(1 грань)={2} "
                  u"area_по_ширине(рабочая ширина x длина)={3}".format(
                      leaf_display, round(total_length_m, 4), round(geom_area, 4),
                      round(pf_area, 4) if pf_area is not None else None))
            if pf_area is not None:
                total_area_m2 = pf_area
            else:
                print(u"Внимание: не удалось определить рабочую ширину профлиста '{0}' - "
                      u"добавьте её в PROFLIST_WORKING_WIDTH_MM. Использована площадь по геометрии "
                      u"(вероятно, площадь одной волны - НЕ подходит для закупки)".format(leaf_display))

        weight_kg = compute_weight_kg(tag, leaf_display, total_length_m, total_area_m2, total_volume_m3, is_stainless, len(obj_ids)) if tag in WEIGHTED_TAGS else 0.0

        if tag is None:
            # Слой не подошёл ни под один код категории (Т/У/П/Л/Б/Д/Дт/Мп/АКП/Сл/...) -
            # раньше он молча уезжал в блок "металл" вместе с настоящими профилями и терялся
            # среди них. Теперь такие слои собираются отдельным блоком в самом низу таблицы,
            # чтобы их было видно и легко проверить/переименовать.
            cat = u"unknown"
            print(u"Внимание: слой '{0}' не распознан ни в одну категорию - вынесен в блок "
                  u"'Нераспознано' внизу таблицы (вес не считается)".format(leaf_display))
        else:
            cat = TAG_TO_CATEGORY.get(tag, u"main")
            if is_stainless:
                cat = u"stainless"
        print(u"[категория] слой='{0}' -> тег='{1}' категория='{2}' объектов={3}".format(leaf_display, tag, cat, len(obj_ids)))

        qty = len(obj_ids) if cat == u"fasteners" else 0

        display_name = leaf_display
        if is_sheet_tag:
            sheet_count, sheets_area_m2, sheets_weight_kg, sheet_w_mm, sheet_h_mm = sheet_nesting_totals(tag, leaf_display, is_stainless)
            if sheet_count:
                # "Л 2" -> "Л 2 - 1250х2500": размер листа-заготовки из раскроя
                # (unroll_nest.py) добавляется к имени только в отображаемой
                # строке - все расчёты (parse_dims, ключ Document User Text и
                # т.п.) по-прежнему используют исходный leaf_display, без суффикса.
                display_name = u"{0} - {1}х{2}".format(leaf_display, int(round(sheet_w_mm)), int(round(sheet_h_mm)))
        else:
            sheet_count, sheets_area_m2, sheets_weight_kg = 0, 0.0, 0.0

        row = (display_name, weight_kg, total_area_m2, total_length_m, laser_len_m, total_volume_m3, qty,
               sheet_count, sheets_area_m2, sheets_weight_kg, tag)
        rows_by_cat[cat].append(row)

        summary_key = (tag if tag is not None else u"unknown", is_stainless)
        if summary_key not in summary_by_key:
            summary_by_key[summary_key] = {
                u"tag": summary_key[0],
                u"is_stainless": is_stainless,
                u"weight_kg": 0.0,
                u"area_m2": 0.0,
                u"length_m": 0.0,
                u"volume_m3": 0.0,
                u"sheet_count": 0,
                u"sheets_area_m2": 0.0,
                u"sheets_weight_kg": 0.0,
                u"layers": [],
            }
        entry = summary_by_key[summary_key]
        entry[u"weight_kg"] += weight_kg
        entry[u"area_m2"] += total_area_m2
        entry[u"length_m"] += total_length_m
        entry[u"volume_m3"] += total_volume_m3
        entry[u"sheet_count"] += sheet_count
        entry[u"sheets_area_m2"] += sheets_area_m2
        entry[u"sheets_weight_kg"] += sheets_weight_kg
        entry[u"layers"].append(leaf_display)

    total_rows = sum(len(rows_by_cat[c]) for c in CATEGORY_ORDER)
    if total_rows == 0:
        print(u"Нет данных для экспорта (все слои пустые или исключены).")
        return

    save_path = rs.SaveFileName("Сохранить спецификацию как", "Excel Files (*.xlsx)|*.xlsx||", None, "Спецификация.xlsx")

    if save_path:
        summary_path = os.path.splitext(save_path)[0] + u".summary.json"
        try:
            summary_data = {
                u"generated_from": save_path,
                u"materials": list(summary_by_key.values()),
            }
            # ensure_ascii=True -> чистый ASCII на выходе (кириллица уйдёт как \uXXXX),
            # это не портит JSON и снимает всю py2/py3-возню с unicode/str при записи в файл.
            with io.open(summary_path, "w", encoding="utf-8") as f:
                f.write(json.dumps(summary_data, ensure_ascii=True, indent=2))
            print(u"Сводка по материалам для merge_specs_to_business.py сохранена: {0}".format(summary_path))
        except Exception as ex:
            print(u"Внимание: не удалось сохранить сводку по материалам (.summary.json): {0}".format(ex))
    else:
        print(u"Внимание: путь сохранения не указан - сводка по материалам (.summary.json) "
              u"для merge_specs_to_business.py не создана (нечего называть).")

    excel_type = System.Type.GetTypeFromProgID("Excel.Application")
    if excel_type is None:
        print(u"ОШИБКА: Microsoft Excel не найден на этом компьютере. "
              u"Экспорт использует COM-автоматизацию Excel.Application - "
              u"нужен установленный Microsoft Excel (Windows).")
        return
    excel = System.Activator.CreateInstance(excel_type)
    excel.Visible = True
    excel.DisplayAlerts = False

    wb = excel.Workbooks.Add()
    sheet = wb.Worksheets(1)
    sheet.Name = "Спецификация"

    def excel_color(r, g, b):
        return r + (g * 256) + (b * 65536)

    def lighten_rgb(rgb, factor=0.45):
        """Осветляет цвет к белому - используется для чередующихся строк
        внутри блока, чтобы полоса была того же оттенка, что и заливка
        категории, но заметно светлее."""
        r, g, b = rgb
        return (
            int(round(r + (255 - r) * factor)),
            int(round(g + (255 - g) * factor)),
            int(round(b + (255 - b) * factor)),
        )

    HEADER_FILL = excel_color(255, 224, 178)

    # Цвета категорий храним как RGB-кортежи (а не сразу excel_color),
    # чтобы из них же вывести более светлый вариант для чередующихся строк.
    CATEGORY_RGB = {
        u"stainless": (230, 217, 245),  # бледно-сиреневый
        u"board": (198, 239, 206),      # бледно-зелёный
        u"akp": (255, 199, 206),        # бледно-красный
        u"mp": (204, 229, 255),         # бледно-голубой
        u"triplex": (204, 255, 255),    # бледно-бирюзовый
        u"sl": (255, 242, 156),         # бледно-жёлтый
        u"beton": (217, 217, 217),      # бледно-серый
        u"fasteners": (222, 202, 176),  # бледно-бежевый
        u"unknown": (255, 153, 153),    # насыщенно-красный - "внимание", не путать с бледно-красным АКП
    }
    MAIN_STRIPE_RGB = (240, 240, 240)  # для блока "металл" (без своей заливки) - светло-серая полоса
    TOTAL_ROW_RGB = (217, 217, 217)         # заливка строки "ИТОГО"
    TOTAL_PLUS10_ROW_RGB = (235, 235, 235)  # заливка строки "ИТОГО +10%" (чуть светлее)

    CATEGORY_FILLS = dict((cat, excel_color(*rgb)) for cat, rgb in CATEGORY_RGB.items())
    CATEGORY_STRIPE_FILLS = dict((cat, excel_color(*lighten_rgb(rgb))) for cat, rgb in CATEGORY_RGB.items())
    MAIN_STRIPE_FILL = excel_color(*MAIN_STRIPE_RGB)
    TOTAL_ROW_FILL = excel_color(*TOTAL_ROW_RGB)
    TOTAL_PLUS10_ROW_FILL = excel_color(*TOTAL_PLUS10_ROW_RGB)

    headers = [u"№", u"Наименование", u"Вес, кг", u"Площадь, м2", u"Длина, м.п.", u"Лазерная резка, м.п.", u"Объём, м3", u"Кол-во",
               u"Кол-во листов", u"Листы, м2", u"Листы, кг"]
    for col, text in enumerate(headers, start=1):
        sheet.Cells(1, col).Value2 = text
    sheet.Range("A1:K1").Font.Bold = True
    sheet.Range("A1:K1").Interior.Color = HEADER_FILL

    def col_letter(col):
        return chr(ord("A") + col - 1)

    def write_block_rows(start_row, first_item_no, block_rows, fill, stripe_fill):
        """Пишет все строки блока ОДНИМ обращением к Excel через
        Range.Value2 = 2D-массив, вместо N обращений по ячейкам
        (было: 2 Value2 + до 5 NumberFormat на каждую строку) - на
        спецификациях в сотни позиций это заметно быстрее, чем
        поячеечная запись. Итоговые значения в ячейках те же самые.
        Чередующиеся строки (stripe_fill) красятся отдельно - это
        по одному свойству на строку, а не по 8 значений, так что
        основной выигрыш в скорости (пакетная запись значений) не теряется."""
        row_count = len(block_rows)
        arr = System.Array.CreateInstance(System.Object, row_count, 11)
        item_no = first_item_no
        for i, (name, weight_kg, area_m2, length_m, laser_m, volume_m3, qty,
                sheet_count, sheets_area_m2, sheets_weight_kg, _tag) in enumerate(block_rows):
            arr[i, 0] = u"{0}.".format(item_no)
            arr[i, 1] = name
            arr[i, 2] = round(weight_kg, 2) if weight_kg else 0.0
            arr[i, 3] = round(area_m2, 2) if area_m2 else 0.0
            arr[i, 4] = round(length_m, 2) if length_m else 0.0
            arr[i, 5] = round(laser_m, 2) if laser_m else 0.0
            arr[i, 6] = round(volume_m3, 4) if volume_m3 else 0.0
            arr[i, 7] = qty if qty else None  # None -> пустая ячейка, как и раньше
            arr[i, 8] = sheet_count if sheet_count else None  # None -> пустая, если раскрой не запускали
            arr[i, 9] = round(sheets_area_m2, 2) if sheets_area_m2 else 0.0
            arr[i, 10] = round(sheets_weight_kg, 2) if sheets_weight_kg else 0.0
            item_no += 1

        end_row = start_row + row_count - 1
        sheet.Range("A{0}:K{1}".format(start_row, end_row)).Value2 = arr
        try:
            sheet.Range("C{0}:G{1}".format(start_row, end_row)).NumberFormat = "0.00"
            sheet.Range("J{0}:K{1}".format(start_row, end_row)).NumberFormat = "0.00"
        except Exception:
            # На некоторых конфигурациях Excel/локали пакетная установка
            # NumberFormat на весь диапазон падает ("Нельзя установить свойство
            # NumberFormat класса Range") - как и остальные NumberFormat в этом
            # файле, оборачиваем в try/except: числа в ячейках уже записаны
            # (Value2 выше), это только вопрос отображения (2 знака после запятой).
            pass
        if fill is not None:
            sheet.Range("A{0}:K{1}".format(start_row, end_row)).Interior.Color = fill
        if stripe_fill is not None:
            for i in range(1, row_count, 2):
                r = start_row + i
                sheet.Range("A{0}:K{0}".format(r)).Interior.Color = stripe_fill
        return end_row, item_no

    TAG_SORT_ORDER = {
        "t": 0, "u": 1, "p": 2, "rod": 3, "channel": 4, "dt": 5,
        "proflist": 6, "l": 7, "b": 8, "bolt": 9, "washer": 10, "nut": 11,
    }

    # Сведения о позициях блоков в готовом листе - нужны ТОЛЬКО для переноса
    # в дневной расчёт (merge_into_daily_workbook): там материалы в
    # БазаДанных3 становятся формулами-ссылками на конкретные ячейки этого
    # же листа ("=<этот лист>!L14" и т.п.), а не готовыми числами - поэтому
    # нужно знать точные номера строк ИТОГО/ИТОГО+10% каждого блока уже
    # ПОСЛЕ того, как лист построен (заранее их не предсказать - позиции
    # зависят от количества позиций в каждой категории у конкретной модели).
    category_row_info = {}  # cat -> {"start","end","itogo","itogo10"}
    main_first_l_row = None  # первая строка тега "l" в блоке "main" (граница для L-формулы)
    main_l_thickness_rows = []  # [(row, thickness_mm), ...] - для резки по толщине
    sheet_thickness_rows = {u"akp": [], u"mp": []}  # cat -> [(row, thickness_mm), ...]
    board_rows = []  # [(row, "Брус"/"Доска"/..., w_mm, h_mm), ...] - брус/доска по размеру
    triplex_rows = []  # [(row, total_thickness_mm), ...] - триплекс по суммарной толщине ("6+6"->12)

    row_idx = 2
    item_no = 1
    first_block_written = False
    for cat in CATEGORY_ORDER:
        block_rows = rows_by_cat[cat]
        if not block_rows:
            continue
        block_rows = sorted(block_rows, key=lambda r: (TAG_SORT_ORDER.get(r[10], 999), r[0]))
        if first_block_written:
            row_idx += 1  # отступ в 1 пустую строку между блоками
        first_block_written = True
        fill = CATEGORY_FILLS.get(cat)
        stripe_fill = CATEGORY_STRIPE_FILLS.get(cat, MAIN_STRIPE_FILL)

        block_start_row = row_idx
        block_end_row, item_no = write_block_rows(block_start_row, item_no, block_rows, fill, stripe_fill)
        row_idx = block_end_row + 1

        for i, row_tuple in enumerate(block_rows):
            r_num = block_start_row + i
            r_tag = row_tuple[10]
            if cat == u"main" and r_tag == u"l":
                if main_first_l_row is None:
                    main_first_l_row = r_num
                dims = parse_dims(row_tuple[0])
                main_l_thickness_rows.append((r_num, dims[0] if dims else None))
            elif cat in sheet_thickness_rows and r_tag == cat:
                dims = parse_dims(row_tuple[0])
                sheet_thickness_rows[cat].append((r_num, dims[0] if dims else None))
            elif cat == u"board" and r_tag == u"d":
                dims = parse_dims(row_tuple[0])
                words = row_tuple[0].split()
                first_word = words[0] if words else u""
                if len(dims) >= 2:
                    board_rows.append((r_num, first_word, dims[0], dims[1]))
            elif cat == u"triplex" and r_tag == u"triplex":
                dims = parse_dims(row_tuple[0])
                triplex_rows.append((r_num, sum(dims) if dims else None))

        sheet.Cells(row_idx, 2).Value2 = u"ИТОГО"
        sheet.Cells(row_idx, 2).Font.Bold = True
        itogo_row = row_idx
        for col in (3, 4, 5, 6, 7, 8, 9, 10, 11):
            cell = sheet.Cells(row_idx, col)
            cell.Formula = "=SUM({0}{1}:{0}{2})".format(col_letter(col), block_start_row, block_end_row)
            try:
                cell.NumberFormat = "0.00"
            except Exception:
                pass
        sheet.Range("A{0}:K{0}".format(row_idx)).Interior.Color = TOTAL_ROW_FILL
        row_idx += 1

        sheet.Cells(row_idx, 2).Value2 = u"ИТОГО +10%"
        sheet.Cells(row_idx, 2).Font.Bold = True
        sheet.Cells(row_idx, 2).Font.Italic = True
        for col in (3, 4, 5, 6, 7, 8, 9, 10, 11):
            cell = sheet.Cells(row_idx, col)
            cell.Formula = "={0}{1}*1.1".format(col_letter(col), itogo_row)
            try:
                cell.NumberFormat = "0.00"
            except Exception:
                pass
        sheet.Range("A{0}:K{0}".format(row_idx)).Interior.Color = TOTAL_PLUS10_ROW_FILL

        if cat == u"main" and main_first_l_row is not None:
            # Доп. колонка L (без заголовка - только в строках ИТОГО/ИТОГО+10%
            # этого блока) - объединённый вес металла ОДНИМ числом для
            # переноса в дневной расчёт как "Металл СТ3": вес профилей/
            # двутавра/швеллера/профлиста по факту (колонка C) + вес
            # ЛИСТОВОГО металла (тег "Л") - но для листов берём РЕАЛЬНЫЙ
            # закупаемый вес по раскрою (колонка K "Листы, кг", с учётом
            # отходов), А НЕ вес самой детали (C) - если раскрой уже
            # выполнялся в unroll_nest.py (K>0 для этой строки). Если
            # раскрой ещё не выполнялся (K=0) - fallback на C для ЭТОЙ
            # ЖЕ строки, чтобы вес листа не терялся вовсе, просто он
            # тогда занижен (вес детали без отходов) - подсказка, что
            # стоит сначала прогнать раскрой. Реализовано через SUMIFS,
            # а не через простое разбиение диапазона, именно чтобы не
            # терять C для ещё не раскроенных листов.
            non_sheet_part = u"SUM(C{0}:C{1})".format(block_start_row, main_first_l_row - 1) \
                if main_first_l_row > block_start_row else u""
            sheet_part = (
                u"SUMIFS(C{0}:C{1},K{0}:K{1},0)+SUMIFS(K{0}:K{1},K{0}:K{1},\">0\")"
            ).format(main_first_l_row, block_end_row)
            metal_formula = u"=" + u"+".join(p for p in (non_sheet_part, sheet_part) if p)
            sheet.Cells(itogo_row, 12).Formula = metal_formula
            sheet.Cells(itogo_row + 1, 12).Formula = "=L{0}*1.1".format(itogo_row)
            try:
                sheet.Cells(itogo_row, 12).NumberFormat = "0.00"
                sheet.Cells(itogo_row + 1, 12).NumberFormat = "0.00"
            except Exception:
                pass

        category_row_info[cat] = {
            u"start": block_start_row, u"end": block_end_row,
            u"itogo": itogo_row, u"itogo10": itogo_row + 1,
        }

        block_range = sheet.Range("A{0}:K{1}".format(block_start_row, row_idx))
        block_range.Borders.LineStyle = 1
        block_range.Borders.Weight = 2

        row_idx += 1

    sheet.Range("A1:K1").Borders.LineStyle = 1
    sheet.Range("A1:K1").Borders.Weight = 2

    last_data_row = row_idx - 1
    if last_data_row >= 2:
        # Автофильтр на весь диапазон (все блоки + пустые строки-разделители
        # между ними), а не только на первый непрерывный блок - иначе Excel
        # сам обрежет фильтр по первой пустой строке.
        sheet.Range("A1:K{0}".format(last_data_row)).AutoFilter()

    try:
        window = excel.ActiveWindow
        window.SplitColumn = 0
        window.SplitRow = 1
        window.FreezePanes = True
    except Exception:
        pass

    sheet.Columns.AutoFit()

    if save_path:
        wb.SaveAs(save_path)
        print(u"Готово. Файл сохранён: {0}".format(save_path))
    else:
        print(u"Готово. Файл создан в Excel (сохраните вручную - путь не был указан).")

    # ---- Перенос в сегодняшний расчёт (опционально) ----
    # Спецификация выше уже создана и сохранена в любом случае - это НЕ
    # заменяет обычный экспорт, а дополнительный шаг поверх него.
    answer = rs.MessageBox(
        u"Перенести эту спецификацию в сегодняшний расчёт (копия шаблона, "
        u"таблица {0} на листе «{1}»)?".format(BUSINESS_TABLE_NAME, BUSINESS_SHEET_NAME),
        4, u"Перенос в дневной расчёт")
    if answer != 6:  # rs.MessageBox: 1 OK, 2 Cancel, 3 Abort, 4 Retry, 5 Ignore, 6 Yes, 7 No
        print(u"Перенос в дневной расчёт пропущен.")
        return

    work_folder = rs.BrowseForFolder(None, u"Папка с шаблоном и дневными расчётами")
    if not work_folder:
        print(u"Перенос в дневной расчёт отменён - папка не выбрана.")
        return

    try:
        daily_path, created_new = resolve_daily_workbook_path(work_folder)
    except Exception as ex:
        print(u"ОШИБКА: {0}".format(ex))
        return

    if created_new:
        print(u"Сегодняшнего расчёта ещё не было - создана копия шаблона: {0}".format(daily_path))
    else:
        print(u"Найден сегодняшний расчёт, добавляю в него: {0}".format(daily_path))
        try:
            backup_path = _make_backup_copy(daily_path)
            print(u"Резервная копия на случай ошибки: {0}".format(backup_path))
        except Exception as ex:
            print(u"ВНИМАНИЕ: не удалось сделать резервную копию дневного расчёта ({0}) - "
                  u"перенос ОТМЕНЁН. Возможные причины: нет прав на запись в эту папку, не "
                  u"хватает места на диске, или файл сейчас занят другой программой.".format(ex))
            return

    code = rs.GetString(u"Код товара (для имени листа, например 'ВПСД-1.1')", u"")
    if code is None or not code.strip():
        print(u"Перенос в дневной расчёт отменён - код товара не указан.")
        return
    code = code.strip()

    default_title = os.path.splitext(os.path.basename(save_path))[0] if save_path else u"Товар"
    title = rs.GetString(u"Название товара", default_title)
    if title is None:
        print(u"Перенос в дневной расчёт отменён.")
        return
    title = title.strip() or default_title

    qty = rs.GetInteger(u"Количество изделий", 1, 1)
    if qty is None:
        qty = 1

    dims = rs.GetString(u"Габариты ДхШхВ (можно оставить пустым)", u"")
    if dims is None:
        dims = u""

    merge_report = []
    ok = merge_into_daily_workbook(
        excel, daily_path, wb, code, title, qty, dims,
        category_row_info, main_l_thickness_rows, sheet_thickness_rows,
        board_rows, triplex_rows, summary_by_key, merge_report)
    print(u"\n".join(merge_report))
    if not ok:
        print(u"Перенос в дневной расчёт НЕ выполнен (см. ошибку выше).")


if __name__ == "__main__":
    main()