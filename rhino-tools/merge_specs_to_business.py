# -*- coding: utf-8 -*-
"""
merge_specs_to_business.py - переносит итоги спецификаций (.summary.json,
которые теперь пишет export_to_excel.py рядом с самим .xlsx) от НЕСКОЛЬКИХ
моделей Rhino в виде НОВЫХ СТРОК в бизнес-таблицу БазаДанных3 (лист
"Расчетный" файла вида "_______12.08.xlsx").

Как и check_layer_name.py, это ЕДИНСТВЕННЫЙ (наравне с ним) файл из тех,
что не требует Rhino - запускается обычным python3 на компьютере, отдельно
от Rhino. Требует пакет openpyxl (pip install openpyxl).

ЧТО ДЕЛАЕТ:
  1 модель Rhino = 1 новая строка в БазаДанных3 (одна единица товара).
  Для каждой модели читается .summary.json (создаётся export_to_excel.py
  автоматически рядом с сохранённой спецификацией), из него берутся ИТОГИ
  ПО ТЕГАМ (не по отдельным слоям) и раскладываются по существующим
  колонкам таблицы БазаДанных3, которые ищутся по названию материала в
  строке 4 листа "Расчетный" (а не по фиксированной букве колонки - так
  перенос переживёт добавление/перестановку колонок в таблице).

  Соответствие тег -> материал (см. MATERIAL_MAP ниже):
    t/u/p/rod/dt/channel (не нержавейка)         -> "Металл СТ3"      (вес, кг)
    l - лист металл (не нержавейка)               -> "Металл СТ3"      (вес, кг)
    akp - АКП                                      -> "АКП 3 мм."       (площадь, м2)
    mp  - монолитный поликарбонат                  -> "Поликарбонат монолитный 5 мм" (площадь, м2)
    b   - бетон                                    -> "ВБЛ (архитектурный бетон)" (вес, кг)

  Для листовых тегов (l/akp/mp) используется ПРАВИЛО: если для слоя
  выполнялся раскрой в unroll_nest.py (sheet_count > 0 в .summary.json) -
  берётся площадь/вес РЕАЛЬНЫХ ЗАКУПАЕМЫХ ЛИСТОВ (sheets_area_m2 /
  sheets_weight_kg, с учётом отходов раскроя) - это и есть "где указано
  сколько листов, берём эту информацию". Если раскрой не выполнялся -
  берётся площадь/вес по самим деталям (area_m2 / weight_kg) - "где нету,
  берём то что есть".

  НЕ переносится (нет надёжного источника количества или нет колонки
  в таблице под материал) - выводится в консоль отдельным списком,
  чтобы вписать вручную при необходимости:
    - нержавейка (тег + is_stainless=true) - в таблице нет колонки
      "Металл нерж." (материал есть в справочнике "сводная материалов",
      но под него не заведена колонка в БазаДанных3)
    - proflist (профлист) - колонка "Профлист с20 2000х1150" считается
      в ШТУКАХ листов, а export_to_excel.py/unroll_nest.py не считают
      кол-во листов для профлиста (SHEET_TAGS = l/mp/akp, профлист туда
      не входит) - угадывать нельзя, впишите вручную
    - d (доска), triplex (триплекс), sl (светодиод. лента),
      bolt/washer/nut (крепёж), unknown (нераспознанные слои) - для них
      в этой таблице либо нет колонки, либо перенос не имеет смысла
      (крепёж/лента не тарифицируются как материал в БазаДанных3)

  Остальные колонки материалов в БазаДанных3 (покраска, брус, гранитная
  крошка, блок питания, лазерная резка по толщинам, второй слот АКП/металл
  и т.п.) НЕ заполняются - для них у export_to_excel.py нет источника
  данных (это не геометрия деталей, а услуги/фурнитура) - остаются
  пустыми, впишите вручную если они нужны для конкретного товара.

  Столбец "С/С за 1 ед." (доп. расходы/работы) - НЕ копируется из
  соседних строк (там у каждого товара СВОЯ формула с конкретными
  цифрами трудозатрат) - оставляется пустым, впишите вручную.

  Остальные формулы таблицы (Итого по материалу, себестоимость,
  цена продажи и т.п.) копируются из последней существующей строки
  таблицы - они используют структурные ссылки ([[#This Row],[...]]),
  которые сами адресуются на свою строку, поэтому работают для новой
  строки без правки.

ЗАПУСК:
    pip install openpyxl
    python3 merge_specs_to_business.py "_______12.08.xlsx" \
        --spec "Скамейка/Спецификация.summary.json" --name "Скамейка ВПСД-2" --qty 1 --dims "2000х600х800" \
        --spec "Навес/Спецификация.summary.json"    --name "Навес ВПСД-5"    --qty 1 \
        -o "_______12.08_обновлено.xlsx"

    --name/--qty/--dims не обязательны - по умолчанию имя товара берётся
    из имени файла .summary.json, кол-во = 1, габариты пустые.
    -o не обязателен - по умолчанию пишется НОВЫЙ файл рядом с исходным
    (с суффиксом "_обновлено"), исходный файл никогда не перезаписывается
    молча.
"""

import argparse
import json
import os
import re
import sys

try:
    import openpyxl
    from openpyxl.utils import get_column_letter, range_boundaries
except ImportError:
    sys.stderr.write("Нужен пакет openpyxl: pip install openpyxl\n")
    raise

SHEET_NAME = u"Расчетный"
TABLE_NAME = u"БазаДанных3"
HEADER_ROW = 4  # строка с человекочитаемыми названиями материалов

# tag -> (единица измерения из .summary.json, которую использовать,
#         название материала, ТОЧНО как в строке 4 листа "Расчетный")
# is_stainless=True для t/u/p/rod/l НЕ попадает сюда - обрабатывается отдельно
# (в таблице нет колонки "Металл нерж.").
NON_SHEET_METAL_TAGS = ("t", "u", "p", "rod", "dt", "channel")

MATERIAL_MAP = {
    # тег -> (материал в строке 4, поле-источник для НЕ листовых тегов)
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

# Для отчёта о несоответствии толщины (в имени слоя) и толщины, зашитой
# в название колонки таблицы (например слой "АКП 4" попадёт в колонку
# "АКП 3 мм." - материал верный, толщина в справочнике отличается).
def _first_layer_thickness_mm(layers):
    for name in layers:
        nums = re.findall(r"\d+[.,]?\d*", name)
        if nums:
            return float(nums[0].replace(",", "."))
    return None


def _column_thickness_mm(material_name):
    nums = re.findall(r"\d+[.,]?\d*", material_name)
    return float(nums[-1].replace(",", ".")) if nums else None


def find_material_column(ws, min_col, max_col, material_name):
    """Ищет колонку по точному названию материала в строке 4 (первое
    совпадение слева направо - в этом файле некоторые материалы встречаются
    несколько раз в разных "слотах" таблицы, берём первый)."""
    for col in range(min_col, max_col + 1):
        v = ws.cell(row=HEADER_ROW, column=col).value
        if isinstance(v, str) and v.strip() == material_name:
            return col
    return None


def adjust_bare_row_refs(formula, old_row, new_row):
    """Формулы таблицы используют структурные ссылки
    ([[#This Row],[Столбец..]]) - они сами адресуются на свою строку и
    их трогать не нужно. Но встречаются и обычные ссылки на конкретную
    ячейку той же строки (например '...+BH7') - их нужно сдвинуть на
    новую строку. Паттерн: 1-3 заглавные ЛАТИНСКИЕ буквы (номер колонки)
    сразу перед числом old_row, не являющиеся частью абсолютной ссылки
    ($E$3) и не являющиеся частью цифр внутри имени колонки таблицы
    (Столбец... - там кириллица, латиница туда не матчится)."""
    pattern = re.compile(r"(?<![A-Za-z0-9$])([A-Z]{1,3})" + str(old_row) + r"(?!\d)")
    return pattern.sub(lambda m: m.group(1) + str(new_row), formula)


def load_summary(path):
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return data


def build_row_values(summary, report):
    """Возвращает dict: материал (название из строки 4) -> число, которое
    нужно вписать в соответствующую колонку. report - список строк для
    печати (что перенесено, что пропущено и почему)."""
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


def _copy_style(src_cell, dst_cell):
    dst_cell._style = src_cell._style


def _row_has_content(ws, row, max_col):
    return any(ws.cell(row=row, column=c).value not in (None, "") for c in range(1, max_col + 1))


def _bump_formula_refs(formula, data_last_row_old, block_start_old, block_end_old, delta=1):
    """Сдвигает НЕструктурные ('голые') ссылки на ячейки внутри формулы:
    - если ссылка указывает ровно на старую последнюю строку данных таблицы
      (конец диапазона вида BK7:BK15) - сдвигаем, чтобы диапазон захватил
      новую строку;
    - если ссылка указывает на строку внутри старого "хвоста" под таблицей
      (Итого/Монтаж/Доставка/Итоговая сумма) - сдвигаем вместе с ним.
    Структурные ссылки БазаДанных3[[#This Row],[...]] эту функцию не видят
    как совпадения (кириллица вне [A-Z], см. adjust_bare_row_refs)."""
    def repl(m):
        col, row_s = m.group(1), m.group(2)
        row = int(row_s)
        if row == data_last_row_old or block_start_old <= row <= block_end_old:
            return u"{0}{1}".format(col, row + delta)
        return m.group(0)
    return re.sub(r"(?<![A-Za-z0-9$])([A-Z]{1,3})(\d+)(?!\d)", repl, formula)


def add_product_row(wb, ws, tbl, name, qty, dims, values, report):
    min_col, min_row, max_col, max_row = range_boundaries(tbl.ref)
    has_totals = bool(tbl.totalsRowCount)
    totals_row = max_row if has_totals else None
    data_last_row = (max_row - 1) if has_totals else max_row
    template_row = data_last_row  # последняя настоящая строка товара - образец формул/стиля

    scan_max_col = min(max(ws.max_column, max_col), 120)

    # --- 1. Сдвигаем "хвост" под таблицей (строка Итого таблицы + всё, что
    # физически идёт под ней с подписями в колонке A - "Монтаж"/"Доставка"/
    # "Итоговая сумма" и т.п.) на одну строку вниз, чтобы освободить место
    # под новую строку товара сразу под последней существующей.
    if has_totals:
        block_start = totals_row
        block_end = block_start
        scan_limit = block_start + 200
        while block_end + 1 <= scan_limit and _row_has_content(ws, block_end + 1, scan_max_col):
            block_end += 1

        merges_to_shift = [r for r in list(ws.merged_cells.ranges) if r.min_row >= block_start and r.max_row <= block_end]
        for r in merges_to_shift:
            ws.unmerge_cells(str(r))

        snapshot = {}
        for r in range(block_start, block_end + 1):
            for c in range(1, scan_max_col + 1):
                cell = ws.cell(row=r, column=c)
                snapshot[(r, c)] = (cell.value, cell._style)

        for r in range(block_start, block_end + 1):
            for c in range(1, scan_max_col + 1):
                ws.cell(row=r, column=c).value = None

        for (r, c), (val, style) in snapshot.items():
            new_cell = ws.cell(row=r + 1, column=c)
            if isinstance(val, str) and val.startswith("="):
                val = _bump_formula_refs(val, data_last_row, block_start, block_end)
            new_cell.value = val
            new_cell._style = style

        for r in merges_to_shift:
            ws.merge_cells(start_row=r.min_row + 1, start_column=r.min_col,
                            end_row=r.max_row + 1, end_column=r.max_col)

        new_row = block_start  # освободившееся место сразу под последним товаром
        new_totals_row = totals_row + 1
        tbl.ref = "{0}{1}:{2}{3}".format(
            get_column_letter(min_col), min_row, get_column_letter(max_col), new_totals_row)
    else:
        new_row = data_last_row + 1
        tbl.ref = "{0}{1}:{2}{3}".format(
            get_column_letter(min_col), min_row, get_column_letter(max_col), new_row)

    # --- 2. Пишем саму новую строку товара, копируя формулы/стиль
    # построчного "движка" таблицы из template_row (данные, которые
    # шагом выше НЕ трогали - он остался на месте).
    ws.cell(row=new_row, column=min_col, value=name)
    _copy_style(ws.cell(row=template_row, column=min_col), ws.cell(row=new_row, column=min_col))

    qty_col = min_col + 1
    ws.cell(row=new_row, column=qty_col, value=qty)
    _copy_style(ws.cell(row=template_row, column=qty_col), ws.cell(row=new_row, column=qty_col))

    dims_col = min_col + 2
    if dims:
        ws.cell(row=new_row, column=dims_col, value=dims)
    _copy_style(ws.cell(row=template_row, column=dims_col), ws.cell(row=new_row, column=dims_col))

    filled_cols = set([min_col, qty_col, dims_col])

    for material_name, qty_value in values.items():
        col = find_material_column(ws, min_col, max_col, material_name)
        if col is None:
            report.append(u"  ВНИМАНИЕ: материал '{0}' не найден в строке {1} таблицы - "
                           u"значение {2:.2f} НЕ записано, впишите вручную".format(
                               material_name, HEADER_ROW, qty_value))
            continue
        ws.cell(row=new_row, column=col, value=round(qty_value, 3))
        _copy_style(ws.cell(row=template_row, column=col), ws.cell(row=new_row, column=col))
        filled_cols.add(col)

    manual_input_cols = []
    template_last_col = max(
        (c for c in range(1, scan_max_col + 1) if ws.cell(row=template_row, column=c).value not in (None, "")),
        default=max_col)
    for col in range(min_col + 3, template_last_col + 1):
        if col in filled_cols:
            continue
        template_val = ws.cell(row=template_row, column=col).value
        new_cell = ws.cell(row=new_row, column=col)
        _copy_style(ws.cell(row=template_row, column=col), new_cell)

        if isinstance(template_val, str) and template_val.startswith("="):
            if TABLE_NAME + "[" in template_val:
                new_cell.value = adjust_bare_row_refs(template_val, template_row, new_row)
            else:
                # формула без структурных ссылок на таблицу - типично
                # ручной ввод конкретных цифр для СОСЕДНЕГО товара
                # (например себестоимость доп.работ) - копировать нельзя.
                header = ws.cell(row=HEADER_ROW, column=col).value
                manual_input_cols.append(header or get_column_letter(col))
        elif col <= max_col and template_val not in (None, ""):
            header = ws.cell(row=HEADER_ROW, column=col).value
            manual_input_cols.append(header or get_column_letter(col))

    if manual_input_cols:
        report.append(u"  (!) требуют ручного заполнения для '{0}': {1}".format(
            name, u"; ".join(str(h) for h in manual_input_cols)))

    return new_row


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("business_xlsx", help="Путь к _______12.08.xlsx (или его копии)")
    parser.add_argument("--spec", action="append", required=True, dest="specs",
                         help="Путь к .summary.json (можно указывать несколько раз - по одному на модель)")
    parser.add_argument("--name", action="append", default=[], dest="names",
                         help="Название товара для соответствующего --spec (по порядку). "
                              "Если не хватает - берётся имя файла .summary.json")
    parser.add_argument("--qty", action="append", default=[], dest="qtys", type=int,
                         help="Кол-во изделий для соответствующего --spec (по порядку, по умолчанию 1)")
    parser.add_argument("--dims", action="append", default=[], dest="dims_list",
                         help="Габариты (ДхШхВ) для соответствующего --spec (по порядку, по умолчанию пусто)")
    parser.add_argument("-o", "--output", default=None,
                         help="Путь для сохранения результата (по умолчанию - рядом с исходным файлом, "
                              "с суффиксом _обновлено; исходный файл никогда не перезаписывается)")
    args = parser.parse_args()

    if not os.path.isfile(args.business_xlsx):
        sys.exit(u"Файл не найден: {0}".format(args.business_xlsx))

    wb = openpyxl.load_workbook(args.business_xlsx)
    if SHEET_NAME not in wb.sheetnames:
        sys.exit(u"В файле нет листа '{0}'".format(SHEET_NAME))
    ws = wb[SHEET_NAME]
    if TABLE_NAME not in ws.tables:
        sys.exit(u"На листе '{0}' нет таблицы '{1}'".format(SHEET_NAME, TABLE_NAME))
    tbl = ws.tables[TABLE_NAME]

    report = []
    for i, spec_path in enumerate(args.specs):
        if not os.path.isfile(spec_path):
            sys.exit(u"Файл сводки не найден: {0}".format(spec_path))
        name = args.names[i] if i < len(args.names) else os.path.splitext(os.path.basename(spec_path))[0]
        qty = args.qtys[i] if i < len(args.qtys) else 1
        dims = args.dims_list[i] if i < len(args.dims_list) else u""

        summary = load_summary(spec_path)
        report.append(u"=== {0} ({1}) ===".format(name, spec_path))
        values = build_row_values(summary, report)
        new_row = add_product_row(wb, ws, tbl, name, qty, dims, values, report)
        report.append(u"  -> записано строкой {0} в таблицу {1}".format(new_row, TABLE_NAME))

    if args.output:
        out_path = args.output
    else:
        base, ext = os.path.splitext(args.business_xlsx)
        out_path = base + u"_обновлено" + ext

    wb.save(out_path)

    print(u"\n".join(report))
    print(u"\nГотово. Сохранено: {0}".format(out_path))
    print(u"Исходный файл не изменён: {0}".format(args.business_xlsx))


if __name__ == "__main__":
    main()
