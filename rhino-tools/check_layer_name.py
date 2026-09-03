# -*- coding: utf-8 -*-
"""
check_layer_name.py - офлайн-проверка совместимости имён слоёв с export_to_excel.py.

ЕДИНСТВЕННЫЙ файл в rhino-tools/, который запускается ОБЫЧНЫМ Python 3 на
компьютере, а НЕ внутри Rhino. Все остальные скрипты в этой папке требуют
rhinoscriptsyntax/RhinoCommon и работают только через EditPythonScript в
Rhino 8 - см. CLAUDE.md.

ЗАЧЕМ: имя слоя в Rhino - это одновременно и человекочитаемое название
сортамента, и точный входной формат для classify_layer() в
export_to_excel.py. Слово, которое выглядит как правильный сортамент, может
не совпасть с кодом вообще (уедет в блок "Нераспознано") или, что опаснее,
совпасть НЕ С ТЕМ кодом и получить неверную формулу веса (например
"Профнастил ..." тихо считается прутком, "Двутавр 10" - доской). Гадать по
таблице кодов "на глаз" ненадёжно - этот скрипт вызывает РЕАЛЬНУЮ функцию
classify_layer() из export_to_excel.py и печатает точный результат.

КАК ЭТО РАБОТАЕТ БЕЗ RHINO: classify_layer()/matches_prefix()/parse_dims()
в export_to_excel.py - чистые строковые функции, они не трогают
rhinoscriptsyntax/Rhino/System. Но сам файл безусловно импортирует эти три
модуля в первых строках, поэтому обычный `import` вне Rhino упал бы. Этот
скрипт перед импортом подставляет в sys.modules пустые модули-заглушки под
этими именами - импортируется только то, что реально нужно для проверки
имени слоя.

ЗАПУСК:
    python3 check_layer_name.py "Труба 40х40х3" "Профнастил С8" "МПК 4мм"

Без аргументов - интерактивный режим (вводите имена по одному, Ctrl+D для выхода):
    python3 check_layer_name.py
"""

import os
import sys
import types

for _mod_name in ("rhinoscriptsyntax", "Rhino", "System"):
    sys.modules.setdefault(_mod_name, types.ModuleType(_mod_name))

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from export_to_excel import (  # noqa: E402
    classify_layer,
    is_excluded,
    has_stainless_marker,
    parse_dims,
)


def check(raw_name):
    leaf = raw_name.split("::")[-1].strip()

    if is_excluded(leaf):
        return u"ИСКЛЮЧЁН из спецификации (служебный слой Point/Default/Свет/...)"

    tag = classify_layer(leaf)
    if tag is None:
        return u"НЕ РАСПОЗНАН -> уедет в блок «Нераспознано» (безопасно, но без веса)"

    dims = parse_dims(leaf)
    stainless = u" + нержавейка (найдено 'Н')" if has_stainless_marker(leaf) else u""
    return u"тег='{0}'{1}, числа из имени={2}".format(tag, stainless, dims)


def main():
    names = sys.argv[1:]
    if names:
        for name in names:
            print(u"{0!r:40s} -> {1}".format(name, check(name)))
        return

    print(u"Введите имя слоя и нажмите Enter (Ctrl+D для выхода):")
    try:
        for line in sys.stdin:
            line = line.rstrip(u"\n")
            if not line.strip():
                continue
            print(u"  -> {0}".format(check(line)))
    except (EOFError, KeyboardInterrupt):
        pass


if __name__ == "__main__":
    main()
