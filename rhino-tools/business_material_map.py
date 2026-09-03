# -*- coding: utf-8 -*-
"""
business_material_map.py - ЕДИНСТВЕННЫЙ источник правил "тег export_to_excel.py
-> материал в бизнес-таблице БазаДанных3" (лист "Расчетный" файла вида
"_______12.08.xlsx"). Используется ДВУМЯ разными путями переноса:

  1. merge_specs_to_business.py - офлайн-перенос через openpyxl (см. тот файл).
  2. export_to_excel.py - перенос НАПРЯМУЮ из Rhino через COM-автоматизацию
     Excel (см. merge_into_business_workbook() в export_to_excel.py).

Оба должны применять ОДИНАКОВЫЕ правила сопоставления, поэтому сама логика
(какой тег в какую колонку и по какому полю) живёт здесь ОДИН раз - если
меняешь правила, меняй только здесь. Этот файл НЕ импортирует ни openpyxl,
ни rhinoscriptsyntax/Rhino/System - чистый Python (re, только стандартная
библиотека), поэтому безопасно импортируется из ОБОИХ окружений (Rhino
Python и обычный python3 на компьютере).

Полное описание правил переноса и того, что сознательно НЕ переносится -
см. докстринг merge_specs_to_business.py (там это расписано подробно, здесь
не дублируется).
"""

import re

SHEET_NAME = u"Расчетный"
TABLE_NAME = u"БазаДанных3"
MATERIAL_LABEL_ROW = 4  # строка с человекочитаемыми названиями материалов на листе SHEET_NAME

MATERIAL_MAP = {
    # тег -> (материал в строке MATERIAL_LABEL_ROW, поле-источник для НЕ листовых тегов)
    "t": (u"Металл СТ3", "weight_kg"),
    "u": (u"Металл СТ3", "weight_kg"),
    "p": (u"Металл СТ3", "weight_kg"),
    "rod": (u"Металл СТ3", "weight_kg"),
    "dt": (u"Металл СТ3", "weight_kg"),
    "channel": (u"Металл СТ3", "weight_kg"),
    "b": (u"ВБЛ (архитектурный бетон)", "weight_kg"),
}
# Листовые теги (l/akp/mp) обрабатываются отдельно - для них действует
# правило "sheet_count>0 -> листы из раскроя, иначе -> деталь как есть"
SHEET_MATERIAL_MAP = {
    "l": u"Металл СТ3",
    "akp": u"АКП 3 мм.",
    "mp": u"Поликарбонат монолитный 5 мм",
}


def _first_layer_thickness_mm(layers):
    for name in layers:
        nums = re.findall(r"\d+[.,]?\d*", name)
        if nums:
            return float(nums[0].replace(",", "."))
    return None


def _column_thickness_mm(material_name):
    nums = re.findall(r"\d+[.,]?\d*", material_name)
    return float(nums[-1].replace(",", ".")) if nums else None


def adjust_bare_row_refs(formula, old_row, new_row):
    """Формулы таблицы БазаДанных3 используют структурные ссылки
    ([[#This Row],[Столбец..]]) - они сами адресуются на свою строку и их
    трогать не нужно. Но встречаются и обычные ссылки на конкретную ячейку
    ТОЙ ЖЕ строки (например '...+BH7') - их нужно сдвинуть на новую строку.
    Паттерн: 1-3 заглавные ЛАТИНСКИЕ буквы (номер колонки) сразу перед
    числом old_row, не являющиеся частью абсолютной ссылки ($E$3) и не
    являющиеся частью цифр внутри имени колонки таблицы (Столбец... - там
    кириллица, латиница туда не матчится). Используется и merge_specs_to_
    business.py (openpyxl), и export_to_excel.py (COM) - см. докстринг
    файла."""
    pattern = re.compile(r"(?<![A-Za-z0-9$])([A-Z]{1,3})" + str(old_row) + r"(?!\d)")
    return pattern.sub(lambda m: m.group(1) + str(new_row), formula)


def build_row_values(summary, report):
    """summary - dict с ключом "materials" (список записей из
    export_to_excel.py::summary_by_key.values() - либо напрямую в памяти,
    либо загруженный из .summary.json). report - список строк для печати
    (что перенесено, что пропущено и почему) - вызывающий код сам решает,
    выводить ли их через print()/консоль Rhino.

    Возвращает dict: материал (название из строки MATERIAL_LABEL_ROW) ->
    число, которое нужно вписать в соответствующую колонку."""
    values = {}  # material_name -> накопленное значение (может суммироваться из нескольких тегов)

    for entry in summary.get(u"materials", []):
        tag = entry.get(u"tag")
        is_stainless = bool(entry.get(u"is_stainless"))
        layers = entry.get(u"layers", [])
        layers_txt = u", ".join(layers)

        if tag == u"unknown":
            if layers:
                report.append(u"  ! НЕРАСПОЗНАННЫЕ слои (не перенесены, проверьте имена): {0}".format(layers_txt))
            continue

        if is_stainless and tag in ("t", "u", "p", "rod", "l"):
            w = entry.get(u"weight_kg", 0.0)
            report.append(u"  - пропущено: нержавейка тег='{0}' вес={1:.2f} кг (слои: {2}) - "
                           u"в БазаДанных3 нет колонки 'Металл нерж.', впишите вручную".format(tag, w, layers_txt))
            continue

        if tag in SHEET_MATERIAL_MAP:
            material_name = SHEET_MATERIAL_MAP[tag]
            sheet_count = entry.get(u"sheet_count", 0) or 0
            if sheet_count > 0:
                if material_name == u"Металл СТ3":
                    qty = entry.get(u"sheets_weight_kg", 0.0)
                    unit = u"кг (по РЕАЛЬНЫМ листам-заготовкам из раскроя)"
                else:
                    qty = entry.get(u"sheets_area_m2", 0.0)
                    unit = u"м2 (по РЕАЛЬНЫМ листам-заготовкам из раскроя)"
            else:
                if material_name == u"Металл СТ3":
                    qty = entry.get(u"weight_kg", 0.0)
                    unit = u"кг (по деталям - раскрой в unroll_nest.py ещё не выполнялся)"
                else:
                    qty = entry.get(u"area_m2", 0.0)
                    unit = u"м2 (по деталям - раскрой в unroll_nest.py ещё не выполнялся)"

            # Сравнение толщины имеет смысл только для АКП/поликарбоната -
            # у них толщина в мм зашита прямо в название колонки. Для "Л"
            # (лист металла) материал в этой таблице всегда "Металл СТ3" -
            # "3" в названии это марка стали (Ст3), а не миллиметры,
            # сравнивать её с толщиной листа нельзя.
            thickness = _first_layer_thickness_mm(layers) if material_name != u"Металл СТ3" else None
            col_thickness = _column_thickness_mm(material_name) if material_name != u"Металл СТ3" else None
            if thickness is not None and col_thickness is not None and abs(thickness - col_thickness) > 1e-6:
                report.append(u"  ВНИМАНИЕ: слой(и) '{0}' толщиной {1} мм перенесены в колонку '{2}' "
                               u"(толщина в названии колонки - {3} мм, другого слота под эту толщину в "
                               u"таблице нет) - проверьте цену/материал вручную".format(
                                   layers_txt, thickness, material_name, col_thickness))

            values[material_name] = values.get(material_name, 0.0) + qty
            report.append(u"  + тег='{0}': {1:.2f} {2} -> колонка '{3}' (слои: {4})".format(
                tag, qty, unit, material_name, layers_txt))
            continue

        if tag in MATERIAL_MAP:
            material_name, field = MATERIAL_MAP[tag]
            qty = entry.get(field, 0.0)
            values[material_name] = values.get(material_name, 0.0) + qty
            report.append(u"  + тег='{0}': {1:.2f} -> колонка '{2}' (слои: {3})".format(
                tag, qty, material_name, layers_txt))
            continue

        # proflist, d, triplex, sl, bolt, washer, nut и всё прочее не в картах выше
        w = entry.get(u"weight_kg", 0.0)
        a = entry.get(u"area_m2", 0.0)
        report.append(u"  - пропущено: тег='{0}' (вес={1:.2f} кг, площадь={2:.2f} м2, слои: {3}) - "
                       u"нет надёжного источника количества/колонки в БазаДанных3, впишите вручную".format(
                           tag, w, a, layers_txt))

    return values


# ============================================================================
# ВТОРОЙ механизм переноса - "живые ссылки" (используется export_to_excel.py
# ::merge_into_daily_workbook(), НЕ используется merge_specs_to_business.py).
#
# В отличие от build_row_values() выше (которая даёт ГОТОВОЕ ЧИСЛО, посчитанное
# в момент переноса), здесь материал в БазаДанных3 становится ФОРМУЛОЙ,
# ссылающейся на конкретную ячейку встроенного листа спецификации
# ("<Код товара>-Спецификация") - правишь строку в спецификации, пересчитывается
# и бизнес-таблица, без повторного переноса. Источник - лист "Спецификация",
# который пишет export_to_excel.py::main(): 11 стандартных колонок (см.
# SPEC_COL) плюс ОДНА дополнительная колонка L (SPEC_METAL_HELPER_COL) в
# строках ИТОГО/ИТОГО+10% блока "main" - см. её докстринг в export_to_excel.py
# рядом с местом, где она пишется.
# ============================================================================

SUMMARY_SHEET_NAME = u"сводная материалов"
SUMMARY_TABLE_NAME = u"Материалы"
SUMMARY_NO_COL = 1      # A - № (формула =ROW()-1, сама себя нумерует)
SUMMARY_CATEGORY_COL = 2  # B - категория (выпадающий список, см. SUMMARY_CATEGORY_LIST)
SUMMARY_NAME_COL = 3    # C - наименование материала (по нему ищет INDEX/MATCH в "Расчетный")
SUMMARY_UNIT_COL = 4    # D - единица измерения
SUMMARY_PRICE_COL = 5   # E - цена за единицу (то, что нужно вписать вручную)
MISSING_PRICE_FILL_RGB = (255, 255, 153)  # бледно-жёлтый - "внимание, впишите цену"

# Список категорий листа "сводная материалов" (тот же порядок, что и в
# выпадающем списке колонки B) - используется, когда автоматика добавляет
# туда новый материал (см. SHEET_TAG_SUMMARY_CATEGORY/tag_summary_category
# ниже) и должна проставить категорию, а не оставлять её пустой.
SUMMARY_CATEGORY_LIST = [
    u"Металл", u"Металлообработка", u"Листовые материалы", u"Дерево",
    u"Бетон/отсыпка", u"Стекло", u"Резка", u"Обработка/покраска",
    u"Электрика/освещение", u"Крепёж/фурнитура", u"Разное",
]

# tag (или "laser") -> категория в "сводная материалов" - используется ТОЛЬКО
# при автодобавлении отсутствующего материала (merge_into_daily_workbook),
# чтобы не оставлять новую строку без категории (иначе выпадет из выпадающего
# списка/фильтра и опять станет "трудно найти" - ровно то, что и просили
# исправить).
TAG_SUMMARY_CATEGORY = {
    "t": u"Металл", "u": u"Металл", "p": u"Металл", "rod": u"Металл",
    "dt": u"Металл", "channel": u"Металл", "l": u"Металл", "proflist": u"Металл",
    "stainless": u"Металл",
    "beton": u"Бетон/отсыпка",
    "akp": u"Листовые материалы", "mp": u"Листовые материалы",
    "laser": u"Резка",
    "d": u"Дерево",
    "triplex": u"Стекло",
    "sl": u"Электрика/освещение",
    "fasteners": u"Крепёж/фурнитура",
    "paint": u"Обработка/покраска", "treatment": u"Обработка/покраска",
}


def tag_summary_category(tag):
    return TAG_SUMMARY_CATEGORY.get(tag, u"Разное")

# Стандартные колонки листа "Спецификация" (единственный источник порядка
# колонок - см. `headers` в export_to_excel.py::main()).
SPEC_COL = {
    "no": "A", "name": "B", "weight": "C", "area": "D", "length": "E",
    "laser": "F", "volume": "G", "qty": "H", "sheet_count": "I",
    "sheet_area": "J", "sheet_weight": "K",
}
SPEC_METAL_HELPER_COL = "L"

# Категория (см. CATEGORY_ORDER в export_to_excel.py) -> (материал в БазаДанных3
# - ТОЧНО как в MATERIAL_LABEL_ROW, колонка-источник в листе "Спецификация").
# Значение берётся из строки ИТОГО+10% этой категории. akp/mp сюда не входят -
# для них название материала зависит от толщины конкретной модели, собирается
# динамически (см. sheet_material_name).
CATEGORY_LINK_MAP = {
    "beton": (u"ВБЛ (архитектурный бетон)", SPEC_COL["weight"]),
    "stainless": (u"Металл нерж.", SPEC_COL["weight"]),
    "fasteners": (u"Крепёж", SPEC_COL["weight"]),
}
# sl (светодиодная лента)/paint/treatment сюда не входят - единого названия
# материала у заказчика нет, колонка ищется по ключевым словам (см.
# LED_KEYWORDS/PAINT_KEYWORDS/TREATMENT_KEYWORDS) прямо в export_to_excel.py.
SHEET_CATEGORY_PREFIX = {
    "akp": u"АКП",
    "mp": u"Поликарбонат монолитный",
}

# Материал не называется единообразно во всех файлах заказчика (у кого-то
# "Гибкий неон LED", у кого-то могло бы быть просто "Светодиодная лента") -
# ищем колонку по любому из ключевых слов, а не по точному имени.
LED_KEYWORDS = (u"неон", u"светодиод", u"led")
PAINT_KEYWORDS = (u"покраска",)
TREATMENT_KEYWORDS = (u"обработка", u"пропитка")
TRIPLEX_PREFIX = u"Триплекс"


def _format_ru_number(x):
    """3.0 -> '3', 2.5 -> '2,5' - десятичная запятая, без лишних нулей у целых."""
    x = round(float(x), 1)
    if x == int(x):
        return str(int(x))
    return u"{0:.1f}".format(x).replace(".", u",")


def _format_ru_decimal1(x):
    """3.0 -> '3,0', 2.5 -> '2,5' - ВСЕГДА один знак после запятой (даже для
    целых) - именно так называются колонки лазерной резки ('2,0 мм',
    '3,0 мм'), в отличие от sheet_material_name (там у целых толщины без
    десятых - 'АКП 3 мм.')."""
    return u"{0:.1f}".format(round(float(x), 1)).replace(".", u",")


def sheet_material_name(tag, thickness_mm):
    """Каноничное название материала для akp/mp - используется, когда нужно
    ДОБАВИТЬ материал в 'сводная материалов' (там своей колонки под каждую
    толщину ещё может не быть, поэтому берём свой единый формат). Для ПОИСКА
    уже существующей колонки в БазаДанных3 это имя НЕ подходит напрямую -
    пунктуация после числа в реальном файле не единая ('АКП 3 мм.' с точкой,
    но 'Поликарбонат монолитный 5 мм' без) - см. find_column_by_prefix_and_
    thickness, которая ищет по префиксу+числу, а не по точной строке."""
    prefix = SHEET_CATEGORY_PREFIX.get(tag)
    if prefix is None or thickness_mm is None:
        return None
    return u"{0} {1} мм.".format(prefix, _format_ru_number(thickness_mm))


def find_column_by_prefix_and_thickness(header_texts, prefix, thickness_mm, tolerance=0.05):
    """header_texts - итерируемое (col_index, text) из строки MATERIAL_LABEL_ROW
    листа 'Расчетный'. Ищет столбец, чей текст начинается с prefix И содержит
    число, равное thickness_mm - независимо от пунктуации после числа
    (точка/её отсутствие, 'мм'/'мм.') - так найдутся и 'АКП 3 мм.', и
    'Поликарбонат монолитный 5 мм' одним и тем же способом. Возвращает
    col_index или None."""
    for col, text in header_texts:
        if not text or not text.startswith(prefix):
            continue
        nums = re.findall(r"\d+[.,]?\d*", text[len(prefix):])
        if not nums:
            continue
        try:
            val = float(nums[0].replace(u",", u"."))
        except ValueError:
            continue
        if abs(val - thickness_mm) < tolerance:
            return col
    return None


def find_column_by_prefix_and_dims(header_texts, prefix, w_mm, h_mm, tolerance=0.5):
    """Как find_column_by_prefix_and_thickness, но по ДВУМ числам (сечение
    бруса/доски WxH) - сравнивает оба порядка (WxH и HxW), потому что в
    имени слоя и в названии колонки размеры не всегда идут в одном и том
    же порядке ('Брус 50х30' и 'Брус 30х50' - одно и то же сечение)."""
    for col, text in header_texts:
        if not text or not text.startswith(prefix):
            continue
        nums = re.findall(r"\d+[.,]?\d*", text[len(prefix):])
        if len(nums) < 2:
            continue
        try:
            a, b = float(nums[0].replace(u",", u".")), float(nums[1].replace(u",", u"."))
        except ValueError:
            continue
        if (abs(a - w_mm) < tolerance and abs(b - h_mm) < tolerance) or \
           (abs(a - h_mm) < tolerance and abs(b - w_mm) < tolerance):
            return col
    return None


def find_triplex_column(header_texts, total_thickness_mm, tolerance=0.5):
    """Колонки триплекса называются суммой слоёв ('Триплекс 15+15'), а не
    одним числом толщины - обычный find_column_by_prefix_and_thickness
    взял бы только первое число (15) вместо суммы (30). Складывает ВСЕ
    числа после префикса и сравнивает с total_thickness_mm."""
    for col, text in header_texts:
        if not text or not text.startswith(TRIPLEX_PREFIX):
            continue
        nums = re.findall(r"\d+[.,]?\d*", text[len(TRIPLEX_PREFIX):])
        if not nums:
            continue
        try:
            total = sum(float(n.replace(u",", u".")) for n in nums)
        except ValueError:
            continue
        if abs(total - total_thickness_mm) < tolerance:
            return col
    return None


def find_column_by_keyword(header_texts, keywords):
    """Первая колонка, чей текст содержит любое из keywords (без учёта
    регистра) - для материалов без строгого единого названия у заказчика
    (покраска/обработка/светодиодная лента - обычно один канонический
    вариант на всё, но подписан может быть по-разному)."""
    for col, text in header_texts:
        if not text:
            continue
        low = text.lower()
        for kw in keywords:
            if kw.lower() in low:
                return col
    return None


def laser_cut_material_name(thickness_mm):
    """'Лазерная резка <N>,0 мм' - ТОЧНО в формате существующих колонок/
    строк 'сводная материалов' (запятая, БЕЗ точки на конце - в отличие от
    sheet_material_name)."""
    if thickness_mm is None:
        return None
    return u"Лазерная резка {0} мм".format(_format_ru_decimal1(thickness_mm))
