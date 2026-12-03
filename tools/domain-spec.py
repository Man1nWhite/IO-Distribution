#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Доменная спецификация конфигуратора: строки, каналы, шкафы, симуляции.

Единый источник правды о домене листа «1» (какой номер строки что значит,
сколько каналов занимает, в какой шкаф уходит) плюс статические проверки
`Module1.bas`, симуляции проходов 1–4 ЭТАПА 2.2 и синхронизация
производных артефактов. Стандартная библиотека, без зависимостей.

Канон домена (закреплён симуляциями ниже):
  * активные строки: 27–37, 47, 49–55 (строка 48, `tDS-718 CR` /
    «Конвертер RS-485/Ethernet», удалена и запрещена к возвращению);
  * строка 47 — HART-мультиплексор `TREI S240HC-0`: параллельный отвод
    0 каналов, занимает только ширину DIN-рейки, привязывается к модулю
    строк 28–32 и едет с ним в один шкаф при `D13=YES` и `D13=NO`
    (в `ROWS_SEPARATE` не входит);
  * проход 4 (строка 52) считает занятость `oldAI` ТОЛЬКО по проходу 2
    (строка 51, `RTD>AI`) с капом `mCapAI` — мультиплексоры в `oldAI`
    не входят (регрессия P0-1);
  * намеренные исключения: X10 (см. комментарий в `Module1.bas`),
    молчаливый разбор B18/D18.

Запуск:
    python3 tools/domain-spec.py [--check | --validate | --sync | --test |
                                  --dump-spec]

  --check/--validate  статические проверки Module1.bas + симуляции
                      (включая золотой случай Example.xlsm) + дрейф
                      производных артефактов (зеркала README, Module1 в
                      Example.xlsm). 0 — всё сходится и синхронно.
  --sync              обновляет производные артефакты от Module1.bas
                      (строка запасных ширин README; Module1 в
                      Example.xlsm — через проверенный механизм
                      check-example.py, листы не трогаются), затем гоняет
                      --check. Строго идемпотентно: второй запуск не даёт
                      диффа. 0 — успех, иначе 1.
  --test              только симуляции проходов 1–4 (быстро, без Excel).
  --dump-spec         канонический JSON доменной модели.

Код возврата: 0 — всё зелено, 1 — есть расхождение, 2 — неверные аргументы
или --sync не смог обновить артефакт.
"""

import argparse
import importlib.util
import zipfile
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BAS = ROOT / "Module1.bas"
README = ROOT / "README.md"
BOOK = ROOT / "Example.xlsm"
CHECK_EXAMPLE = ROOT / "tools" / "check-example.py"

FAILS = []
CHECKS = 0


def check(ok, label, detail=""):
    global CHECKS
    CHECKS += 1
    if ok:
        print("ok   " + label)
    else:
        FAILS.append(label)
        print("FAIL " + label + (("\n       " + detail) if detail else ""))


# ---------------------------------------------------------------------------
# Доменная модель (единственный источник правды)
# ---------------------------------------------------------------------------

# Активные строки листа «1» — ровно defRows из Module1.bas (порядок важен:
# параллельный массив defLensFallback считается по индексу).
ACTIVE_ROWS = (27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37,
               47, 49, 50, 51, 52, 53, 54, 55)

# Удалённые строки: возвращение в defRows/ROWS_* — ошибка статической
# проверки. Данные в книге (D48) макрос не читает — ручная очистка в Excel.
REMOVED_ROWS = {
    48: {
        "name": "tDS-718 CR",
        "title": "Конвертер RS-485/Ethernet",
        "reason": ("контроллер общается с устройствами ниже по линии без "
                   "отдельного конвертера; строка удалена из конфигуратора"),
    },
}

# Строки модулей (аналоговые — кандидаты для привязки мультиплексора 47).
ANALOG_MODULE_ROWS = (28, 29, 30, 31, 32)
FAM_TC_MOD_ROWS = (28, 29)
FAM_AI_MOD_ROWS = (30, 31, 32)

# Мультиплексор строки 47.
MUX_ROW = 47
MUX_CHANNELS_CONSUMED = 0          # параллельный отвод: пул AI/AO не трогает
MUX_CO_LOCATED_WITH = ANALOG_MODULE_ROWS
MUX_SEPARATE_CABINET = False       # не входит в ROWS_SEPARATE ни при каком D13

# Барьеры.
ROWS_TC_BAR = (49, 50)             # проход 1: входы TC/RTD
ROW_RTD_AI = 51                    # проход 2: только входы AI
ROW_AI_AO = 52                     # проход 4: общий пул AI/AO
ROWS_SEPARATE_EXPECTED = (34, 35, 36, 37, 49, 50, 51, 52, 53, 54, 55)

# Ёмкости модулей (для симуляций; в рантайме источник — Service!D/F).
# AIO.1.16/2 = 16 AI / 2 AO; AIO.2.32/2 = 32 AI / 2 AO; AIO.1.00/2 = 0 AI / 2 AO.
MODULE_CAPACITIES = {
    "AIO.1.16/2": (16, 2),
    "AIO.2.32/2": (32, 2),
    "AIO.1.00/2": (0, 2),
    "AIO.3.12/6": (12, 6),
}

# Золотой случай Example.xlsm (после удаления строки 48) — см. tests.
GOLDEN = {
    "pool": 118,       # 4×(16+2) + 1×AO 2 + 22×(0+2)
    "demand": 55,      # 5 (строка 51) + 50 (строка 52) + 0 (строка 47)
    "mux_units": 4,
    "overflow_warnings": 0,
}

# Намеренные исключения (реестр): правка «по уму» ломает контракт.
INTENTIONAL = {
    "X10_DOUBLING": (
        "INTENTIONAL: X10 is doubled because each DIO module requires both "
        "the DI signal and an Error message signal. — расчёт сигнала X10 в "
        "Module1.bas не править (комментарий рядом с sigDI)."
    ),
    "B18_D18_SILENT": (
        "разбор B18/D18 молчит: текст принимается без предупреждений и "
        "MsgBox (в отличие от D19); новых проверок и окон для B18/D18 "
        "не добавлять."
    ),
}

# Проходы ЭТАПА 2.2 (канон, его же проверяют симуляции).
PASSES = [
    {"pass": 1, "rows": [49, 50], "pool": "входы TC/RTD (mCapAI модулей 28-29)",
     "when": "D13=NO"},
    {"pass": 2, "rows": [51], "pool": "только входы AI (mCapAI модулей 30-32)",
     "when": "D13=NO"},
    {"pass": 3, "rows": [47],
     "pool": "0 каналов; привязка mAnalogOwner к модулю 28-32",
     "when": "D13=NO и D13=YES"},
    {"pass": 4, "rows": [52],
     "pool": "(mCapAI + mCapAO) - oldAI; oldAI = min(занятость строки 51, "
             "mCapAI), строка 47 не участвует",
     "when": "D13=NO"},
]


def domain_spec():
    """Канонический JSON-представление доменной модели."""
    rows = {}
    for r in ACTIVE_ROWS:
        if r in FAM_TC_MOD_ROWS:
            rows[str(r)] = {"kind": "module_tc",
                            "title": "модуль TC/RTD",
                            "channels_consumed_by": "pass1_barriers"}
        elif r in FAM_AI_MOD_ROWS:
            rows[str(r)] = {"kind": "module_ai",
                            "title": "модуль AI/AO",
                            "channels_consumed_by": "pass2/pass4_barriers"}
        elif r == 33:
            rows[str(r)] = {"kind": "module_dio", "title": "DIO"}
        elif r in (34, 35):
            rows[str(r)] = {"kind": "relay", "title": "реле KDI"}
        elif r in (36, 37):
            rows[str(r)] = {"kind": "relay", "title": "реле KDO"}
        elif r == MUX_ROW:
            rows[str(r)] = {
                "kind": "mux",
                "title": "HART-мультиплексор TREI S240HC-0",
                "channels_consumed": MUX_CHANNELS_CONSUMED,
                "co_located_with": list(MUX_CO_LOCATED_WITH),
                "separate_cabinet": MUX_SEPARATE_CABINET,
            }
        elif r in ROWS_TC_BAR:
            rows[str(r)] = {"kind": "barrier", "title": "барьер TC/RTD",
                            "pass": 1}
        elif r == ROW_RTD_AI:
            rows[str(r)] = {"kind": "barrier", "title": "барьер RTD>AI",
                            "pass": 2, "consumes": "ai_only"}
        elif r == ROW_AI_AO:
            rows[str(r)] = {"kind": "barrier", "title": "барьер AI/AO",
                            "pass": 4, "consumes": "ai_and_ao"}
        elif r == 53:
            rows[str(r)] = {"kind": "barrier", "title": "универсальный "
                            "DIO-барьер"}
        else:
            rows[str(r)] = {"kind": "barrier", "title": "барьер KDI"}
    return {
        "active_rows": list(ACTIVE_ROWS),
        "removed_rows": {str(k): v for k, v in REMOVED_ROWS.items()},
        "rows": rows,
        "analog_module_rows": list(ANALOG_MODULE_ROWS),
        "mux": {
            "row": MUX_ROW,
            "channels_consumed": MUX_CHANNELS_CONSUMED,
            "co_located_with": list(MUX_CO_LOCATED_WITH),
            "separate_cabinet": MUX_SEPARATE_CABINET,
            "rows_separate_when_d13_yes": list(ROWS_SEPARATE_EXPECTED),
        },
        "module_capacities": {k: {"ai": v[0], "ao": v[1]}
                              for k, v in MODULE_CAPACITIES.items()},
        "passes": PASSES,
        "golden_example": dict(GOLDEN),
        "intentional_exceptions": dict(INTENTIONAL),
    }


# ---------------------------------------------------------------------------
# Разбор Module1.bas (cp1251 + CRLF — как читают остальные инструменты)
# ---------------------------------------------------------------------------

def bas_text():
    return BAS.read_bytes().decode("cp1251")


def bas_array(name):
    """Array(...) из Module1.bas (переносы «_») — списком чисел."""
    m = re.search(r"(?m)^\s*%s = Array\((.*?)\)" % re.escape(name),
                  bas_text(), re.S)
    if not m:
        return None
    return [int(x) for x in re.findall(r"\d+", m.group(1))]


def bas_rows_const(name):
    """Строки из константы Private Const NAME As String = "27,28,…"

    Поддерживает перенос строки с «_» (как в ROWS_SEPARATE).
    """
    m = re.search(r'(?m)^Private Const %s As String = _?\r?\n?\s*"([\d,]+)"'
                  % re.escape(name), bas_text())
    if not m:
        return None
    return [int(x) for x in m.group(1).split(",")]


def sub_body(name, kind="Sub"):
    """Текст процедуры name до её End Sub/End Function (или None)."""
    m = re.search(r"(?ms)^(?:Private|Public) %s %s\((.*?)\r?\nEnd %s"
                  % (kind, re.escape(name), kind), bas_text())
    return m.group(0) if m else None


# ---------------------------------------------------------------------------
# Статические проверки Module1.bas (п. 4.3 спецификации)
# ---------------------------------------------------------------------------

FORBIDDEN_ROW48 = ("tDS-718", "RS-485", "Ethernet", "Конвертер")


def check_encoding():
    raw = BAS.read_bytes()
    try:
        text = raw.decode("cp1251")
        ok_round = text.encode("cp1251") == raw
    except UnicodeDecodeError as exc:
        check(False, "Module1.bas кодируется в Windows-1251 (E01)", str(exc))
        return
    check(ok_round, "Module1.bas кодируется в Windows-1251 (E01)")
    bare_lf = raw.replace(b"\r\n", b"").count(b"\n")
    check(bare_lf == 0 and raw.endswith(b"\r\n"),
          "Module1.bas: только CRLF и завершающий перевод строки (E02)",
          "голых LF: %d, завершается CRLF: %s"
          % (bare_lf, raw.endswith(b"\r\n")))


def check_row48_removed():
    text = bas_text()
    for s in FORBIDDEN_ROW48:
        check(s not in text,
              "строка 48 удалена: нет %r в Module1.bas" % s)
    # Каждый \b48\b — либо код цифры «48» в разборе текста (AscW(c) - 48),
    # либо (ошибка) упоминание строки 48: массивы, константы, комментарии.
    bad = []
    for no, line in enumerate(text.split("\r\n"), 1):
        if re.search(r"\b48\b", line) and "AscW" not in line:
            bad.append("%d: %s" % (no, line.strip()))
    check(not bad, "каждое число 48 в Module1.bas — код AscW, не строка",
          "; ".join(bad))
    m = re.search(r"(?m)^defRows = Array\((.*?)\)", text, re.S)
    rows48 = m and re.search(r"\b48\b", m.group(1))
    check(not rows48, "48 не входит в defRows")
    for const in ("ROWS_MUX", "ROWS_SEPARATE", "ROWS_BAR_AI_AO",
                  "FAM_TC_MOD", "FAM_TC_BAR", "FAM_AI_MOD", "FAM_AI_BAR",
                  "FAM_DIO_REL", "FAM_DIO_BAR", "ROWS_DIO", "ROWS_KDI",
                  "ROWS_KDO"):
        got = bas_rows_const(const)
        if got is None:
            # константы вида "52" без запятых тоже ловятся regex'ом выше
            check(False, "константа %s разобрана" % const, "не найдена")
            continue
        check(48 not in got, "48 не входит в %s" % const, str(got))


def check_parallel_arrays():
    rows = bas_array("defRows")
    lens = bas_array("defLensFallback")
    check(rows is not None, "defRows разобрана")
    check(lens is not None, "defLensFallback разобрана")
    if rows is None or lens is None:
        return
    check(rows == list(ACTIVE_ROWS),
          "defRows == активные строки домена (27-37, 47, 49-55)",
          "в коде: %s" % rows)
    check(len(rows) == len(lens),
          "параллельные массивы: len(defRows) == len(defLensFallback)",
          "%d против %d" % (len(rows), len(lens)))
    check(all(w > 0 for w in lens),
          "defLensFallback: все ширины > 0", str(lens))
    text = bas_text()
    check("ReDim defLens(LBound(defRows) To UBound(defRows))" in text,
          "defLens размером по defRows (индексная пересылка сохранена)")


def check_row47_rules():
    rows = bas_rows_const("ROWS_MUX")
    sep = bas_rows_const("ROWS_SEPARATE")
    def_rows = bas_array("defRows")
    check(rows == [MUX_ROW], "ROWS_MUX == \"47\"", str(rows))
    check(MUX_ROW in (def_rows or []), "47 входит в defRows")
    if sep is not None:
        check(MUX_ROW not in sep, "47 не входит в ROWS_SEPARATE "
              "(остаётся в шкафу модуля 28-32 при D13=YES)", str(sep))
        check(48 not in sep, "48 не входит в ROWS_SEPARATE", str(sep))
        check(sorted(sep) == sorted(ROWS_SEPARATE_EXPECTED),
              "ROWS_SEPARATE == домен (34-37, 49-55)", str(sep))
    # Проход 3: вызов на верхнем уровне ЭТАПА 2.2 (не внутри If
    # Not gSeparateMode) — 4 пробела, ровно один вызов в модуле.
    text = bas_text()
    top = re.findall(r"(?m)^    РаспределитьМультиплексоры\r?$", text)
    nested = re.findall(r"(?m)^ {5,}РаспределитьМультиплексоры\r?$", text)
    check(len(top) == 1 and not nested,
          "РаспределитьМультиплексоры вызывается на верхнем уровне ЭТАПА 2.2 "
          "(и при D13=YES)",
          "на верхнем уровне: %d, с отступом: %d" % (len(top), len(nested)))
    body = sub_body("РаспределитьМультиплексоры")
    check(body is not None, "процедура РаспределитьМультиплексоры существует")
    if body:
        check("mRow(i) >= 28 And mRow(i) <= 32" in body,
              "проход 3: кандидаты-владельцы — только строки 28-32")
        check("mAnalogOwner(muxes(k)) = mods(best)" in body,
              "проход 3: привязка mAnalogOwner к модулю")
        check("gWarn" in body, "проход 3: пустой список модулей — "
              "предупреждение через gWarn")
        check("Err.Raise" not in body,
              "проход 3: без Err.Raise (раньше — ошибка 38)")
        check(not re.search(r"\bmCh\(|\bcapA\b|\busedA\b", body),
              "проход 3: 0 каналов — пул AI/AO не расходует")
        check("mLen(muxes(k))" in body,
              "проход 3: ширина DIN-рейки участвует в балансировке")


def check_pass4_old_ai():
    """P0-1: oldAI в проходе 4 считает только строку 51 и капается mCapAI."""
    body = sub_body("РаспределитьАналоговыеБарьеры")
    check(body is not None,
          "процедура РаспределитьАналоговыеБарьеры существует")
    if not body:
        return
    check("muxMode" not in body,
          "проход 4: параметр muxMode убран (MUX распределяет проход 3)")
    check("mFam(i) = FAM_AI Or mIsMux(i)" not in body,
          "P0-1: oldAI не суммирует мультиплексоры")
    check("countOld = (mIsBar(i) And mFam(i) = FAM_AI And _" in body
          and "mAnDir(i) = DIR_AI)" in body,
          "P0-1: oldAI = только барьеры прохода 2 (строка 51, RTD>AI)")
    check("If oldAI > mCapAI(mods(k)) Then" in body,
          "P0-1: кап oldAI строго на mCapAI сохранён")
    check("(mCapAI(mods(k)) + mCapAO(mods(k))) - oldAI" in body
          or "(mCapAI + mCapAO) - oldAI" in body,
          "P0-1: свободный пул прохода 4 = (mCapAI + mCapAO) - oldAI",
          "в комментарии/коде формула не найдена")
    check("usedA(k) = oldAI" in body,
          "P0-1: usedA прохода 4 инициализируется из oldAI")
    # Строки 47 не должны упоминаться в учёте каналов вообще.
    check("vbObjectError + 38" not in bas_text(),
          "ошибка 38 убрана (замена — предупреждение в проходе 3)")


def check_intentional():
    text = bas_text()
    check("INTENTIONAL: X10 is doubled because each DIO module requires both"
          in text,
          "X10: намеренный комментарий на месте")
    x10_uses = len(re.findall(r"ЧитатьЧисло\(ws, ADDR_NAMUR_DI\)", text))
    check(x10_uses == 1,
          "X10: расчёт sigDI не тронут (ровно одно чтение ADDR_NAMUR_DI)",
          "вхождений: %d" % x10_uses)
    check("INTENTIONAL: разбор B18/D18 молчит" in text,
          "B18/D18: намеренный комментарий «молчит» на месте")
    m = re.search(r'(?ms)v = ws\.Range\("B18"\)\.Value2.*?'
                  r"reserveText = vbNullString", text)
    check(m is not None, "B18/D18: участок чтения найден")
    if m:
        region = m.group(0)
        check("gWarn" not in region and "MsgBox" not in region,
              "B18/D18: без новых предупреждений и MsgBox в участке чтения")


# ---------------------------------------------------------------------------
# Дрейф производных артефактов (--check без записи)
# ---------------------------------------------------------------------------

def load_check_example():
    """tools/check-example.py — как модуль (имя с дефисом, importlib)."""
    spec = importlib.util.spec_from_file_location("check_example",
                                                   CHECK_EXAMPLE)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def readme_widths_table():
    """{строка: мм} из строки README про defLensFallback (или None)."""
    m = re.search(r"\(`defLensFallback`\), строка → мм:(.*?)(?:\n\n|\Z)",
                  README.read_text(encoding="utf-8"), re.S)
    if not m:
        return None
    table = {}
    for lo, hi, w in re.findall(r"(\d+)(?:\.\.(\d+))?=(\d+)", m.group(1)):
        for row in range(int(lo), int(hi or lo) + 1):
            table[row] = int(w)
    return table


def readme_rows_table():
    """Набор строк из таблицы «| Строки | Что | …» README (или None)."""
    lines = README.read_text(encoding="utf-8").splitlines()
    start = None
    for i, line in enumerate(lines):
        if line.startswith("| Строки |"):
            start = i
            break
    if start is None:
        return None
    rows = set()
    for line in lines[start + 2:]:
        if not line.startswith("|"):
            break
        cell = line.split("|")[1].strip()
        for part in re.split(r"[/,]", cell):
            part = part.strip()
            m = re.match(r"^(\d+)\s*(?:[–-]\s*(\d+))?$", part)
            if not m:
                return None
            lo, hi = int(m.group(1)), int(m.group(2) or m.group(1))
            rows.update(range(lo, hi + 1))
    return rows


def expected_widths_text():
    """Каноническая строка «строка → мм» для README (одна строка)."""
    rows = bas_array("defRows")
    lens = bas_array("defLensFallback")
    if rows is None or lens is None or len(rows) != len(lens):
        return None
    parts, i = [], 0
    while i < len(rows):
        j = i
        while (j + 1 < len(rows) and rows[j + 1] == rows[j] + 1
               and lens[j + 1] == lens[i]):
            j += 1
        if j > i:
            parts.append("%d..%d=%d" % (rows[i], rows[j], lens[i]))
        else:
            parts.append("%d=%d" % (rows[i], lens[i]))
        i = j + 1
    return ", ".join(parts)


def check_drift():
    rows = bas_array("defRows")
    lens = bas_array("defLensFallback")

    # 1. Строка запасных ширин в README (зеркало defLensFallback).
    doc = readme_widths_table()
    want = dict(zip(rows, lens)) if rows and lens and len(rows) == len(lens) \
        else None
    check(doc is not None and want is not None and doc == want,
          "README «Запасные ширины» == defLensFallback (без дрейфа)",
          "в README: %s" % doc)

    # 2. Таблица «Строки» в README (зеркало defRows).
    doc_rows = readme_rows_table()
    check(doc_rows is not None and rows is not None
          and doc_rows == set(rows),
          "README таблица «Строки» == defRows (без дрейфа)",
          "в README: %s" % sorted(doc_rows or []))

    # 3. Module1 в Example.xlsm == Module1.bas (VBA-синхронизация книги).
    try:
        ce = load_check_example()
        with zipfile.ZipFile(BOOK) as zf:
            proj_blob = zf.read(ce.VBA_PROJECT)
        proj = ce.Project(proj_blob)
        module = proj.find(ce.bas_module_name())
        if module is None:
            check(False, "Example.xlsm: Module1 сверяем с Module1.bas",
                  "модуля в книге нет")
        else:
            have = proj.source(module)
            want_bytes = BAS.read_bytes()
            same = have.rstrip(b"\r\n") == want_bytes.rstrip(b"\r\n")
            check(same,
                  "Example.xlsm: Module1 в книге == Module1.bas "
                  "(без дрейфа)",
                  "положить модуль в книгу: python3 tools/domain-spec.py "
                  "--sync")
    except Exception as exc:            # FormatError/OSError/zipfile
        check(False, "Example.xlsm: Module1 сверяем с Module1.bas",
              "%s: %s" % (type(exc).__name__, exc))


# ---------------------------------------------------------------------------
# Симуляции проходов 1–4 (п. 4.4 спецификации)
# ---------------------------------------------------------------------------

FAM_NONE, FAM_TC, FAM_AI, FAM_DIO = 0, 1, 2, 3
DIR_AI, DIR_AI_AO = 1, 3
EPS = 0.0001


class Elem:
    """Экземпляр модуля/барьера/MUX — зеркало m* массивов Module1.bas."""

    def __init__(self, idx, row, name, fam=0, is_bar=False, is_mux=False,
                 ch=0, an_dir=0, cap_ai=0, cap_ao=0, width=1.0, sep=False):
        self.idx = idx
        self.row = row
        self.name = name
        self.fam = fam
        self.is_bar = is_bar
        self.is_mux = is_mux
        self.ch = ch
        self.an_dir = an_dir
        self.cap_ai = cap_ai
        self.cap_ao = cap_ao
        self.width = width
        self.sep = sep
        self.owner = 0
        self.placed = False
        self.cab = 0
        self.cab_kind = None


def _pool_cap(e, fam, dir_type):
    """curCap из РаспределитьАналоговыеБарьеры: ёмкость модуля под пул."""
    if dir_type == DIR_AI_AO:
        if e.fam == FAM_AI:
            return e.cap_ai + e.cap_ao
        if e.fam == FAM_TC:
            return e.cap_ao
        return 0
    if e.fam == fam:
        return e.cap_ai
    return 0


def pass_bars(elems, fam, dir_type, warnings):
    """Зеркало РаспределитьАналоговыеБарьеры (проходы 1, 2, 4)."""
    mods, caps = [], []
    for e in elems:
        if e.placed or e.sep or e.is_bar or e.is_mux:
            continue
        cap = _pool_cap(e, fam, dir_type)
        if cap > 0:
            mods.append(e)
            caps.append(cap)
    bars = [e for e in elems
            if (not e.placed and not e.sep and e.is_bar and e.fam == fam
                and e.an_dir == dir_type and e.owner == 0)]
    if not bars:
        return
    if not mods:
        warnings.append("%d барьеров без модулей" % len(bars))
        return

    used, cnt, total_need = [], [], 0
    for k, m in enumerate(mods):
        old_ai = 0
        old_cnt = 0
        for o in elems:
            if o.owner != m.idx:
                continue
            if dir_type == DIR_AI_AO:
                # P0-1: только проход 2 (строка 51); MUX не участвует.
                count_old = (o.is_bar and o.fam == FAM_AI
                             and o.an_dir == DIR_AI)
            else:
                count_old = (o.fam == fam and o.an_dir == dir_type)
            if count_old:
                old_ai += o.ch
                old_cnt += 1
        if dir_type == DIR_AI_AO and old_ai > m.cap_ai:
            old_ai = m.cap_ai
        used.append(old_ai)
        cnt.append(old_cnt)
        total_need += old_ai

    # Сортировка барьеров по убыванию канала (стабильная, как в VBA).
    bars = sorted(bars, key=lambda e: -e.ch)

    for bar in bars:
        ch = bar.ch
        best, best_score = -1, 0.0
        for k in range(len(mods)):
            if caps[k] - used[k] >= ch:
                score = (used[k] + ch) / caps[k]
                better = best < 0
                if not better and score < best_score - EPS:
                    better = True
                elif not better and abs(score - best_score) <= EPS:
                    if cnt[k] < cnt[best]:
                        better = True
                    elif cnt[k] == cnt[best] and caps[k] > caps[best]:
                        better = True
                if better:
                    best, best_score = k, score
        if best < 0:
            # Условное размещение — предупреждение будет ниже по overflow.
            best, best_score = -1, None
            for k in range(len(mods)):
                score = (used[k] + ch) / caps[k]
                if best_score is None or score < best_score:
                    best, best_score = k, score
        bar.owner = mods[best].idx
        used[best] += ch
        cnt[best] += 1

    overflow = sum(max(0, used[k] - caps[k]) for k in range(len(mods)))
    if overflow > 0:
        warnings.append("переполнение каналов: %d" % overflow)


def pass_mux(elems, warnings):
    """Зеркало РаспределитьМультиплексоры: 0 каналов, балансировка."""
    mods = [e for e in elems
            if 28 <= e.row <= 32 and not e.is_bar and not e.is_mux
            and not e.placed and not e.sep]
    muxes = [e for e in elems
             if e.is_mux and not e.placed and not e.sep and e.owner == 0]
    if not muxes:
        return
    if not mods:
        warnings.append("Мультиплексоры (строка 47, %d шт.) требуют "
                        "аналоговых модулей строк 28-32" % len(muxes))
        return
    cnt = [0] * len(mods)
    lens = [0.0] * len(mods)
    for mux in muxes:
        best = 0
        for i in range(1, len(mods)):
            if cnt[i] < cnt[best] or (cnt[i] == cnt[best]
                                      and lens[i] < lens[best]):
                best = i
        mux.owner = mods[best].idx
        cnt[best] += 1
        lens[best] += mux.width


def place(elems):
    """Упрощённая укладка: группа «модуль + его владельцы» — один шкаф.

    Реальная геометрия реек — домен plan-spec; здесь важно только
    правило «владелец и его элементы в одном шкафу» и вид шкафа
    (M — общий, S — отдельный при D13=YES).
    """
    next_cab = [0]

    def place_group(kind, members):
        next_cab[0] += 1
        for e in members:
            e.cab, e.cab_kind = next_cab[0], kind
            e.placed = True

    # Группы: голова-модуль (28-32, не барьер) + его привязанные элементы.
    for head in list(elems):
        if head.placed or head.sep or head.is_bar:
            continue
        if head.fam not in (FAM_TC, FAM_AI):
            continue
        members = [head] + [e for e in elems
                            if e.owner == head.idx and not e.placed]
        if len(members) > 1:
            place_group("M", members)
    # Одиночные.
    for e in elems:
        if not e.placed:
            place_group("S" if e.sep else "M", [e])


def build(rows_qty, d13_sep_rows=(), warnings=None):
    """Элементы из {row: (name, qty, fam, ...)} — удобство для тестов."""
    warnings = [] if warnings is None else warnings
    elems, idx = [], 0
    for row, spec in sorted(rows_qty.items()):
        name, qty = spec["name"], spec["qty"]
        for _ in range(qty):
            idx += 1
            elems.append(Elem(
                idx=idx, row=row, name=name,
                fam=spec.get("fam", 0),
                is_bar=spec.get("is_bar", False),
                is_mux=spec.get("is_mux", False),
                ch=spec.get("ch", 0),
                an_dir=spec.get("an_dir", 0),
                cap_ai=spec.get("cap_ai", 0),
                cap_ao=spec.get("cap_ao", 0),
                width=spec.get("width", 1.0),
                sep=(row in d13_sep_rows),
            ))
    return elems


def _overflow_count(warnings):
    return sum(1 for w in warnings if "переполнение" in w)


# ---------------------------------------------------------------------------
# Тесты (п. 4.4 спецификации)
# ---------------------------------------------------------------------------

def tests():
    """Симуляции проходов 1–4. Возвращает число провалов."""
    global CHECKS, FAILS
    before = len(FAILS)

    # --- Тест 1–2: золотой случай Example.xlsm --------------------------
    try:
        ce = load_check_example()
        book = ce.Book(BOOK)
        data = book.cells("1")
        svc = book.cells("Service")
        rows = ce.def_rows()
        fam_tc = ce.bas_rows("FAM_TC_MOD")
        fam_ai = ce.bas_rows("FAM_AI_MOD")
        bar_tc = ce.bas_rows("FAM_TC_BAR")
        bar_ai = ce.bas_rows("FAM_AI_BAR")
        row_ao = ce.bas_rows("ROWS_BAR_AI_AO")
        svc_rows = ce.service_rows(svc)

        index = {}      # (key, category) -> [(row, channels)]
        name_index = {}  # key -> [(row, channels)] — как КаналыИзService
        for ref, value in svc.items():
            m = re.match(r"([A-Z]+)(\d+)$", ref)
            if not m or m.group(1) != "E" or isinstance(value, ce.XlError):
                continue
            key = ce.norm_service(ce.as_text(value))
            if not key:
                continue
            row_no = int(m.group(2))
            ch = ce.channels_of(svc.get("F%d" % row_no))
            cat = ce.norm_category(ce.as_text(svc.get("D%d" % row_no) or ""))
            index.setdefault((key, cat), []).append((row_no, ch))
            name_index.setdefault(key, []).append((row_no, ch))

        def cat_ch(name, cat, minimum):
            entries = index.get((ce.norm_service(name),
                                 ce.norm_category(cat)), [])
            for r, ch in sorted(entries):
                if ch is not None and ch >= minimum:
                    return ch
            return None

        def name_ch(name):
            for r, ch in sorted(name_index.get(ce.norm_service(name), [])):
                if ch is not None and ch >= 1:
                    return ch
            return None

        def width_of(name):
            key = ce.norm_service(name)
            for _r, k, _n, w in svc_rows:
                if k == key and w is not None and w > 0:
                    return w
            return None

        elems, idx = [], 0
        qty_by_row = {}
        name_by_row = {}
        for r in rows:
            q = ce.as_number(data.get("D%d" % r))
            if q is None or int(q) <= 0:
                continue
            qty_by_row[r] = int(q)
            name_by_row[r] = ce.as_text(data.get("C%d" % r)).strip()

        for r in sorted(qty_by_row):
            qty = qty_by_row[r]
            name = name_by_row[r]
            width = width_of(name) or 0.0
            if r in fam_tc or r in fam_ai:
                fam = FAM_TC if r in fam_tc else FAM_AI
                cap_ai = cat_ch(name, "module ai", 0) or 0
                cap_ao = cat_ch(name, "module ao", 0) or 0
                base = dict(fam=fam, cap_ai=cap_ai, cap_ao=cap_ao)
            elif r in bar_tc or r in bar_ai:
                fam = FAM_TC if r in bar_tc else FAM_AI
                an_dir = DIR_AI_AO if r in row_ao else DIR_AI
                base = dict(fam=fam, is_bar=True, ch=name_ch(name) or 0,
                            an_dir=an_dir)
            elif r == MUX_ROW:
                base = dict(is_mux=True, ch=0)   # 0-канальный отвод
            else:
                base = {}
            for _ in range(qty):
                idx += 1
                elems.append(Elem(idx=idx, row=r, name=name, width=width,
                                 **base))

        # D13 в примере = No → проходы 1–4 все.
        warnings = []
        pass_bars(elems, FAM_TC, DIR_AI, warnings)
        pass_bars(elems, FAM_AI, DIR_AI, warnings)
        pass_mux(elems, warnings)
        pass_bars(elems, FAM_AI, DIR_AI_AO, warnings)
        place(elems)

        # Пул прохода 4: модули 30-32 (AI+AO) + AO модулей 28-29.
        pool = 0
        for e in elems:
            if e.is_bar or e.is_mux:
                continue
            if e.fam == FAM_AI:
                pool += e.cap_ai + e.cap_ao
            elif e.fam == FAM_TC:
                pool += e.cap_ao
        # Потребность золотого случая: строки 51 + 52 + 47 (не49/50 —
        # у них отдельный TC-пул; у 47 — 0 каналов).
        demand = sum(e.ch for e in elems
                     if e.is_bar and e.row in (ROW_RTD_AI, ROW_AI_AO)) \
            + sum(e.ch for e in elems if e.is_mux)
        mux_units = sum(1 for e in elems if e.is_mux)
        overflow = _overflow_count(warnings)

        check(pool == GOLDEN["pool"],
              "golden: пул AI/AO примера == %d" % GOLDEN["pool"],
              "получено %d" % pool)
        check(demand == GOLDEN["demand"],
              "golden: потребность == %d (5 + 50 + 0)" % GOLDEN["demand"],
              "получено %d" % demand)
        check(mux_units == GOLDEN["mux_units"],
              "golden: 4 единицы TREI S240HC-0 в примере",
              "получено %d" % mux_units)
        check(overflow == 0 and not warnings,
              "golden: 0 предупреждений о переполнении (55 / 118)",
              "; ".join(warnings))
        owned = [e for e in elems if e.is_mux and e.owner]
        check(len(owned) == mux_units and all(
            28 <= next(o for o in elems if o.idx == e.owner).row <= 32
            for e in owned),
            "golden: все MUX привязаны к модулям 28-32")
        colocated = all(
            e.cab == next(o for o in elems if o.idx == e.owner).cab
            for e in owned)
        check(colocated,
              "golden: каждый MUX в шкафу своего модуля 28-32")
        check(all(e.cab_kind == "M" for e in owned),
              "golden: MUX в общих шкафах «M»")
        check(all(e.width > 0 for e in elems if e.is_mux),
              "golden: ширина DIN-рейки MUX из Service!H (> 0)")
        # Строка 48: книга хранит D48=4, макрос её не читает (ручная очистка).
        d48 = ce.as_number(data.get("D48"))
        check(48 not in rows and d48 == 4,
              "golden: строка 48 вне defRows (D48=4 в книге читается "
              "только вручную)",
              "48 в defRows: %s, D48=%r" % (48 in rows, d48))
    except Exception as exc:
        check(False, "golden: Example.xlsm разобран и просимулирован",
              "%s: %s" % (type(exc).__name__, exc))

    # --- Тест 3: D13=YES — co-location, никогда «S» ---------------------
    sep_rows = set(ROWS_SEPARATE_EXPECTED)
    mux_in_sep = MUX_ROW in sep_rows
    check(not mux_in_sep,
          "D13=YES: 47 не входит в ROWS_SEPARATE (иначе MUX уедет в «S»)")
    elems = build({
        31: {"name": "AIO.1.16/2", "qty": 2, "fam": FAM_AI,
             "cap_ai": 16, "cap_ao": 2, "width": 165},
        MUX_ROW: {"name": "TREI S240HC-0", "qty": 2, "is_mux": True,
                  "ch": 0, "width": 112},
    }, d13_sep_rows=sep_rows)
    warnings = []
    # При D13=YES проходы барьеров не идут (If Not gSeparateMode).
    pass_mux(elems, warnings)
    place(elems)
    muxes = [e for e in elems if e.is_mux]
    owners = {e.idx: e for e in elems if not e.is_mux}
    check(all(e.owner in owners for e in muxes),
          "D13=YES: оба MUX привязаны к модулям 28-32", str(warnings))
    check(all(e.cab_kind == "M" for e in muxes),
          "D13=YES: MUX не в шкафу «S»",
          str([(e.cab_kind, e.cab) for e in muxes]))
    check(all(e.cab == owners[e.owner].cab for e in muxes if e.owner in owners),
          "D13=YES: MUX в том же шкафу, что и его модуль")
    check(not warnings, "D13=YES: без предупреждений", str(warnings))

    # --- Тест 4: P0-1, смешанный модуль AIO.1.16/2 (16 AI + 2 AO) ------
    def mixed(row51, mux, row52):
        spec = {
            31: {"name": "AIO.1.16/2", "qty": 1, "fam": FAM_AI,
                 "cap_ai": 16, "cap_ao": 2, "width": 165},
            51: {"name": "ЛПА-151-111", "qty": row51, "fam": FAM_AI,
                 "is_bar": True, "ch": 1, "an_dir": DIR_AI, "width": 23},
            MUX_ROW: {"name": "TREI S240HC-0", "qty": mux, "is_mux": True,
                      "ch": 0, "width": 112},
            52: {"name": "ЛПА-310-100", "qty": row52, "fam": FAM_AI,
                 "is_bar": True, "ch": 1, "an_dir": DIR_AI_AO, "width": 13},
        }
        e = build(spec)
        w = []
        pass_bars(e, FAM_AI, DIR_AI, w)       # проход 2
        pass_mux(e, w)                        # проход 3
        pass_bars(e, FAM_AI, DIR_AI_AO, w)    # проход 4
        return e, w

    e, w = mixed(row51=1, mux=1, row52=17)
    check(not w and sum(x.ch for x in e if x.is_bar) == 18,
          "P0-1 смешанный: 1 (стр. 51) + 1 MUX + 17 (стр. 52) = 18/18, "
          "0 предупреждений", str(w))

    e, w = mixed(row51=1, mux=1, row52=18)
    check(_overflow_count(w) == 1,
          "P0-1 смешанный: 1 + 1 MUX + 18 → переполнение ровно 1 "
          "(warning)", str(w))

    e, w = mixed(row51=20, mux=0, row52=2)
    # 20 строк-51: overflow 4 сообщается ОДИН раз в проходе 2; проход 4
    # видит oldAI = min(20, 16) = 16 и оставляет 2 AO под строку 52.
    check(_overflow_count(w) == 1,
          "P0-1: 20 (стр. 51) → один warning (переполнение 4 в проходе 2), "
          "без дубля в проходе 4", str(w))
    mod = next(x for x in e if x.row == 31)
    row51_ch = sum(x.ch for x in e if x.row == 51)
    old_ai = min(row51_ch, mod.cap_ai)
    check(old_ai == 16 and mod.cap_ai + mod.cap_ao - old_ai == 2,
          "P0-1: кап 16, под строку 52 остаётся 2 AO",
          "oldAI=%d, free=%d" % (old_ai, mod.cap_ai + mod.cap_ao - old_ai))

    # --- Тест 5: P0-1, чисто AO модуль AIO.1.00/2 (0 AI + 2 AO) --------
    def pure_ao(mux, row52):
        spec = {
            32: {"name": "AIO.1.00/2", "qty": 1, "fam": FAM_AI,
                 "cap_ai": 0, "cap_ao": 2, "width": 165},
            MUX_ROW: {"name": "TREI S240HC-0", "qty": mux, "is_mux": True,
                      "ch": 0, "width": 112},
            52: {"name": "ЛПА-310-100", "qty": row52, "fam": FAM_AI,
                 "is_bar": True, "ch": 1, "an_dir": DIR_AI_AO, "width": 13},
        }
        e = build(spec)
        w = []
        pass_mux(e, w)
        pass_bars(e, FAM_AI, DIR_AI_AO, w)
        return e, w

    e, w = pure_ao(mux=1, row52=2)
    check(not w and sum(x.ch for x in e if x.is_bar) == 2,
          "P0-1 чистый AO: 1 MUX + 2 (стр. 52) = 2/2, 0 предупреждений",
          str(w))

    e, w = pure_ao(mux=1, row52=3)
    check(_overflow_count(w) == 1,
          "P0-1 чистый AO: 1 MUX + 3 → переполнение ровно 1", str(w))

    # --- Тест 6: сирота — D47=2 без модулей 28-32 ----------------------
    elems = build({
        MUX_ROW: {"name": "TREI S240HC-0", "qty": 2, "is_mux": True,
                  "ch": 0, "width": 112},
    })
    warnings = []
    try:
        pass_mux(elems, warnings)
        place(elems)
        orphan_ok = (len(warnings) == 1 and "строка 47" in warnings[0]
                     and all(e.placed for e in elems))
        check(orphan_ok,
              "сирота: D47=2 без модулей 28-32 → предупреждение, без "
              "падения, MUX размещены одиночно", str(warnings))
    except Exception as exc:
        check(False, "сирота: D47=2 без модулей 28-32 → предупреждение, "
              "без падения", "%s: %s" % (type(exc).__name__, exc))

    # --- Тест 7: балансировка — 4 MUX по 4 модулям ---------------------
    elems = build({
        31: {"name": "AIO.1.16/2", "qty": 4, "fam": FAM_AI,
             "cap_ai": 16, "cap_ao": 2, "width": 165},
        MUX_ROW: {"name": "TREI S240HC-0", "qty": 4, "is_mux": True,
                  "ch": 0, "width": 112},
    })
    warnings = []
    pass_mux(elems, warnings)
    per_host = {}
    for e in elems:
        if e.is_mux:
            per_host[e.owner] = per_host.get(e.owner, 0) + 1
    check(len(per_host) == 4 and set(per_host.values()) == {1},
          "балансировка: 4 MUX → по 1 на каждый из 4 модулей",
          str(per_host))

    return len(FAILS) - before


# ---------------------------------------------------------------------------
# --sync: производные артефакты от Module1.bas
# ---------------------------------------------------------------------------

def sync_widths_line():
    """Переписывает строку «Запасные ширины» в README канонически."""
    want = expected_widths_text()
    if want is None:
        print("sync: defRows/defLensFallback не разобраны — нечего "
              "синхронизировать")
        return False
    text = README.read_text(encoding="utf-8")
    m = re.search(r"\(`defLensFallback`\), строка → мм:(.*?)(?:\n\n|\Z)",
                  text, re.S)
    if not m:
        print("sync: строка «Запасные ширины» в README не найдена")
        return False
    current = m.group(1)
    replacement = " " + want + "."
    if current == replacement:
        print("sync: README «Запасные ширины» уже сходятся с "
              "defLensFallback — не тронут")
        return True
    new_text = text[:m.start(1)] + replacement + text[m.end(1):]
    README.write_text(new_text, encoding="utf-8")
    print("sync: README «Запасные ширины» обновлён по defLensFallback")
    return True


def sync_book():
    """Module1.bas → Example.xlsm (vbaProject.bin), листы не трогаются."""
    ce = load_check_example()
    try:
        changed = ce.sync_book(BOOK)
    except Exception as exc:
        print("sync: книга не обновлена: %s: %s"
              % (type(exc).__name__, exc))
        return False
    if not changed:
        print("sync: Module1 в Example.xlsm уже совпадает с Module1.bas")
    return True


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def run_static():
    print("-- статические проверки Module1.bas")
    check_encoding()
    check_row48_removed()
    check_parallel_arrays()
    check_row47_rules()
    check_pass4_old_ai()
    check_intentional()


def run_tests_section():
    print("-- симуляции проходов 1–4 (без Excel)")
    tests()


def run_drift():
    print("-- дрейф производных артефактов (README, Example.xlsm)")
    check_drift()


def finish(scope):
    print("\nпроверок: %d, расхождений: %d" % (CHECKS, len(FAILS)))
    if FAILS:
        print("FAIL %s: %s" % (scope, ", ".join(FAILS)))
        return 1
    print("%s: домен, симуляции и артефакты сходятся" % scope)
    return 0


def main(argv):
    parser = argparse.ArgumentParser(
        prog="domain-spec.py",
        description="Доменная спецификация конфигуратора: проверки, "
                    "симуляции, --sync.")
    parser.add_argument("--check", "--validate", dest="check",
                        action="store_true",
                        help="статические проверки + симуляции + дрейф")
    parser.add_argument("--sync", action="store_true",
                        help="обновить производные артефакты и проверить")
    parser.add_argument("--test", action="store_true",
                        help="только симуляции проходов 1-4")
    parser.add_argument("--dump-spec", action="store_true",
                        help="печатает канонический JSON доменной модели")
    args = parser.parse_args(argv[1:])

    if args.dump_spec:
        print(json.dumps(domain_spec(), ensure_ascii=False, indent=2,
                         sort_keys=True))
        return 0

    if args.sync:
        print("== domain-spec: --sync ==")
        ok = sync_widths_line()
        ok = sync_book() and ok
        if not ok:
            print("FAIL domain-spec: --sync не смог обновить артефакты")
            return 2
        print()

    if args.test and not (args.check or args.sync):
        print("== domain-spec: симуляции ==")
        run_tests_section()
        return finish("domain-spec --test")

    print("== domain-spec: проверки ==")
    run_static()
    run_tests_section()
    run_drift()
    return finish("domain-spec --check")


if __name__ == "__main__":
    # Вывод всегда в UTF-8: на Windows в pipe/файл (Git Bash, «> log», CI)
    # Python иначе пишет в ANSI-кодировке (cp1251/cp1252) и падает на «↔»,
    # «−», «—», а в cp1252 и на кириллице (UnicodeEncodeError). Сверяет
    # tools/check-sync.py запуском с PYTHONIOENCODING=cp1252.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv))
