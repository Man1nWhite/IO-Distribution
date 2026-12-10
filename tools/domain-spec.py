#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Единая доменная спецификация: модель строк, зеркала и обещания README.

Консолидирует tools/check-sync.py и tools/check-readme-map.py в один
инструмент и добавляет то, чего у них не было, — каноническую доменную
модель (SPEC ниже) и симулятор проходов 1–4 этапа 2.2 на чистом Python:

  --check (режим по умолчанию)  инварианты доменной модели и зеркала:

      * строка 48 («Конвертер RS-485/Ethernet», tDS-718 CR) удалена: в
        Module1.bas ноль упоминаний, параллельные массивы defRows и
        defLensFallback соразмерны, данные строки 48 старых книг молча
        игнорируются (без ошибок индексов);
      * строка 47 (Hart-мультиплексор TREI S240HC-0) — параллельная съёмка:
        0 каналов, её нет в ROWS_SEPARATE (шкаф «S» не зависит от D13),
        привязка только к моделям AIO.1.* / AIO.3.* с необязательным
        префиксом АРКС400.; детерминированная и сбалансированная;
        сирота — предупреждение;
      * P0-1 регрессионный guard: в общем пуле oldAI считают только по проходу 2
        (строка 51: барьеры mIsBar+FAM_AI+DIR_AI), с ограничением mCapAI,
        «Or mIsMux» нет;
      * rail-budget CLU22: точные модели из SPEC, отдельный rail-equivalent
        на занятую CLU22-рейку; сначала резервируются KDI/KDO для P410,
        затем CLU22 размещаются до DIO/обычных модулей; сценарии и рандом —
        plan-spec.py;
      * реестр намеренного поведения X10_DOUBLING и B18_D18_SILENT:
        комментарии INTENTIONAL в коде на месте (не «чинить»);
      * ошибка 38 снята: vbObjectError + 38 в коде нет;
      * золотой пример Example.xlsm (симуляция): пул AI/AO 118 каналов,
        потребность 55 (строка 51: 5 + строка 52: 50 + строка 47: 0),
        ноль переполнений и предупреждений, 4× мультиплексор привязаны
        только к допустимым AIO.1/AIO.3;
      * зеркала и обещания README (бывшие check-sync.py и check-readme-map.py):
        константы Module1.bas ↔ tools/*-spec.py, таблицы «Строки» и
        «Запасные ширины» ↔ defRows/defLensFallback, номера ошибок ↔ таблица
        «Ошибки», карта процедур ↔ код, векторы ТестРазбораЧисел ↔
        tools/parse-spec.py, раздел «Проверки» ↔ шаги CI ↔ tools/check-all.py
        --list, счётчики README, каталог правил линтера, вывод tools/*.py
        в pipe с cp1252, отложенный выпуск, .githooks/pre-commit, AGENTS.md.

  --sync  перегенерировать помеченные блоки README.md из Module1.bas
        («Запасные ширины» и диапазон строк defRows) и синхронизировать
        книгу: вызывает tools/check-example.py --sync (в Example.xlsm
        меняется только vbaProject.bin, листы и значения — нет). Строго
        идемпотентен: второй прогон — нулевой дифф. Затем запускает --check
        и возвращает его код. Для CI: .github/workflows/sync-domain-spec.yml.

  --test  симуляция проходов 1–4 на чистом Python (без Excel и README):
        золотой пример, P0-1 (смешанный модуль, потолок AI, исключение
        мультиплексора), чистый AO, сирота-мультиплексор, D13=YES,
        балансировка съёмок, игнорирование строки 48.

  --dump-spec [--format json|md]  каноническая модель SPEC и то, что
        объявляет Module1.bas (defRows, ширины, ROWS_*, номера ошибок).

Код возврата: 0 — всё сошлось, 1 — есть расхождение, 2 — ошибка аргументов
или отсутствующие маркеры README.

Что НЕ проверяется: сами правила укладки (зеркала tools/plan-spec.py) и
разбора чисел (зеркала tools/parse-spec.py) — только их параметры и
продублированные числа.
"""

import argparse
import json
import os
import re
import runpy
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BAS = ROOT / "Module1.bas"
README = ROOT / "README.md"
AGENTS = ROOT / "AGENTS.md"
WORKFLOW = ROOT / ".github" / "workflows" / "vba-lint.yml"
SYNC_WORKFLOW = ROOT / ".github" / "workflows" / "sync-domain-spec.yml"
TOOLS = ROOT / "tools"
PLAN_SPEC = TOOLS / "plan-spec.py"
PARSE_SPEC = TOOLS / "parse-spec.py"
CHECK_ALL = TOOLS / "check-all.py"
EXAMPLE = ROOT / "Example.xlsm"
HOOK = ROOT / ".githooks" / "pre-commit"
SELF = Path(__file__).resolve()

# Признак вложенного запуска: проверка вывода в cp1252 запускает и сам
# domain-spec.py — внутри она пропускает себя, иначе рекурсия.
NESTED_ENV = "DOMAIN_SPEC_NESTED"

# Маркеры генерируемых блоков README (их правит только --sync).
WIDTHS_BEGIN = ("<!-- domain-spec:widths begin — генерирует "
                "tools/domain-spec.py --sync, не править вручную -->")
WIDTHS_END = "<!-- domain-spec:widths end -->"
ROWS_BEGIN = "<!-- domain-spec:rows begin -->"
ROWS_END = "<!-- domain-spec:rows end -->"

# ---------------------------------------------------------------------------
# Каноническая доменная модель. Ручная правка — только вместе с Module1.bas
# и README тем же коммитом; --check сверяет модель с кодом в обе стороны.
# ---------------------------------------------------------------------------

SPEC = {
    "version": 1,
    "rows": {
        27: {"kind": "other",
             "desc": "прочие модули — одиночные элементы"},
        28: {"kind": "module", "family": "TC",
             "desc": "модуль TC/RTD"},
        29: {"kind": "module", "family": "TC",
             "desc": "модуль TC/RTD"},
        30: {"kind": "module", "family": "AI",
             "desc": "модуль AI/AO"},
        31: {"kind": "module", "family": "AI",
             "desc": "модуль AI/AO"},
        32: {"kind": "module", "family": "AI",
             "desc": "модуль AI/AO"},
        33: {"kind": "dio",
             "desc": "DIO64/DIO32"},
        34: {"kind": "relay", "desc": "реле KDI"},
        35: {"kind": "relay", "desc": "реле KDI"},
        36: {"kind": "relay", "desc": "реле KDO"},
        37: {"kind": "relay", "desc": "реле KDO"},
        47: {
            "kind": "mux",
            "name": "HART Мультиплексор",
            "model": "TREI S240HC-0",
            "channels_consumed": 0,
            "co_located_with": ["AIO.1.", "AIO.3."],
            "optional_manufacturer_prefix": "АРКС400.",
            "separate_cabinet": False,
            "in_rows_mux": True,
            "in_rows_separate": False,
            "desc": ("параллельная съёмка с AI/AO-сигналов: 0 каналов из пула, "
                     "привязка только к моделям AIO.1.* / AIO.3.* с "
                     "необязательным префиксом АРКС400. (наименьшее число "
                     "привязанных, при равенстве — наименьшая суммарная "
                     "ширина, затем порядок индексов), тот же шкаф при любом "
                     "D13; сирота — предупреждение и одиночное размещение"),
        },
        48: {
            "kind": "removed",
            "forbidden": True,
            "former_name": "Конвертер RS-485/Ethernet (tDS-718 CR)",
            "desc": ("строка удалена из defRows/ROWS_MUX/ROWS_SEPARATE; данные "
                     "строки 48 в старых книгах молча игнорируются — без "
                     "ошибок индексов и без предупреждений"),
        },
        49: {"kind": "barrier", "family": "TC", "direction": "AI",
             "desc": "барьер TC"},
        50: {"kind": "barrier", "family": "TC", "direction": "AI",
             "desc": "барьер RTD"},
        51: {"kind": "barrier", "family": "AI", "direction": "AI",
             "desc": "барьер RTD>AI — только входы AI, никогда не занимает AO"},
        52: {"kind": "barrier", "family": "AI", "direction": "AI_AO",
             "desc": "общие барьеры AI/AO — общий пул с выходами AO TC-модулей"},
        53: {"kind": "barrier", "family": "DIO",
             "desc": "универсальные DIO-барьеры"},
        54: {"kind": "barrier", "family": "DIO",
             "desc": "барьеры KDI (в т.ч. NAMUR, частотные)"},
        55: {"kind": "barrier", "family": "DIO",
             "desc": "барьеры KDI"},
    },
    "rows_order": [27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 37,
                   47, 49, 50, 51, 52, 53, 54, 55],
    "rows_mux": [47],
    "rows_separate": [34, 35, 36, 37, 49, 50, 51, 52, 53, 54, 55],
    "rail_constraints": {
        "budget": "occupied rails + penalty * CLU22 rails <= D18",
        "per_cabinet": True,
        "limit_cell": "D18",
        "clu22": {
            "models": ["AIO.2.32/0.CLU22", "AIO.2.32/2.CLU22"],
            "penalty": 1,
            "priority": "place after P410-reserved KDI/KDO, before DIO and other ordinary modules",
            "share_remaining_capacity": True,
            "count": "distinct occupied rails per cabinet",
        },
    },
    "module_capacities": {
        # Service: категории «module AI»/«module AO», первая годная строка.
        "AIO.1.16/2": {"AI": 16, "AO": 2},
        "AIO.2.32/2": {"AI": 32, "AO": 2},
        "AIO.1.00/2": {"AI": 0, "AO": 2},
    },
    "golden": {
        "book": "Example.xlsm",
        "modules": {"AIO.1.16/2": 4, "AIO.2.32/2": 1, "AIO.1.00/2": 22},
        "mux_qty": 4,
        "pool_channels": 118,   # проход 4: 4×(16+2) + 1×2 + 22×(0+2)
        "demand_channels": 55,  # строка 51: 5 + строка 52: 50 + строка 47: 0
        "overflow": 0,
        "warnings": 0,
    },
    "registry": {
        "X10_DOUBLING": {
            "status": "intentional",
            "where": "Example.xlsm, формула D35 (АРКС400.KDI.8DC24): "
                     "SUM(V10:X10, X10, AC10:AD10)",
            "desc": ("X10 (NAMUR DI) считается дважды: каждый модуль DIO "
                     "требует и сигнал DI, и сигнал сообщения об ошибке"),
            "module1_bas": ("логики удвоения в Module1.bas нет — удвоение "
                            "входит в книгу; комментарий INTENTIONAL над "
                            "ADDR_NAMUR_DI"),
        },
        "B18_D18_SILENT": {
            "status": "intentional",
            "desc": ("B18 разбирается как текст без предупреждения (в "
                     "отличие от D19), дробная часть D18 отбрасывается "
                     "ИзвлечьЧисло — предупреждений и MsgBox нет намеренно"),
            "module1_bas": ("комментарий INTENTIONAL над чтением D18; "
                            "не добавлять валидацию с предупреждениями"),
        },
    },
}

# Константы симулятора — зеркало Private Const из Module1.bas.
FAM_TC, FAM_AI, FAM_DIO = 1, 2, 3
DIR_AI, DIR_AI_AO = 1, 3
EPS = 1e-4                 # PLAN_EPS
BAR_CH_DEFAULT = 1         # BAR_CH_DEFAULT
ANALOG_CH_DEFAULT = 8      # ANALOG_CH_DEFAULT
MAX_LONG = 2147483647      # MAX_LONG
SVC_CAT_AI = "MODULE AI"
SVC_CAT_AO = "MODULE AO"

FAILS = []
CHECKS = 0

# ---------------------------------------------------------------------------
# Чтение источников
# ---------------------------------------------------------------------------


def bas_text():
    return BAS.read_bytes().decode("cp1251")


def bas_const(name):
    """Константа из Module1.bas — строкой, как записана (число или True/False)."""
    m = re.search(r"(?m)^Private Const %s As \w+ = (True|False|[0-9][0-9.]*)#?" %
                  re.escape(name), bas_text())
    if not m:
        return None
    return m.group(1)


def bas_string_const(name):
    m = re.search(r'(?m)^Private Const %s As String = _?\r?\n?\s*"([^"]*)"' %
                  re.escape(name), bas_text())
    if not m:
        return None
    return m.group(1)


def bas_array(name):
    """Array(...) из Module1.bas (переносы строк через «_») — списком чисел."""
    m = re.search(r"(?m)^\s*%s = Array\((.*?)\)" % re.escape(name),
                  bas_text(), re.S)
    if not m:
        return None
    return [int(x) for x in re.findall(r"\d+", m.group(1))]


def py_const(path, name):
    m = re.search(r"(?m)^%s\s*=\s*([0-9][0-9.]*)" % re.escape(name),
                  path.read_text(encoding="utf-8"))
    if not m:
        return None
    return m.group(1)


def readme():
    return README.read_text(encoding="utf-8")


def norm_name(nm):
    """Нормализация наименования — зеркало НормИмяService (регистр, NBSP, пробелы)."""
    return nm.replace("\u00a0", " ").strip().upper()


# ---------------------------------------------------------------------------
# Симуляция проходов 1–4 этапа 2.2 (чистый Python, зеркало VBA)
# ---------------------------------------------------------------------------


class Inst(object):
    """Экземпляр элемента — зеркало параллельных массивов m*() из Module1.bas."""

    __slots__ = ("idx", "row", "name", "length", "ch", "fam", "is_bar",
                 "is_mux", "is_sep", "owner", "cap_ai", "cap_ao", "an_dir")

    def __init__(self, idx, row, name, length, ch, fam, is_bar, is_mux,
                 is_sep, cap_ai=0, cap_ao=0, an_dir=0):
        self.idx = idx
        self.row = row
        self.name = name
        self.length = length
        self.ch = ch
        self.fam = fam
        self.is_bar = is_bar
        self.is_mux = is_mux
        self.is_sep = is_sep
        self.owner = 0
        self.cap_ai = cap_ai
        self.cap_ao = cap_ao
        self.an_dir = an_dir


def build_instances(d13, rows, service, fallback_widths):
    """Чтение листа «1» — зеркало цикла чтения Module1.bas (строки defRows).

    d13: gSeparateMode; is_sep — как в VBA: `gSeparateMode And ВСписке(r,
    ROWS_SEPARATE)`, при D13=NO всегда False. rows: {номер строки:
    (наименование, количество)}; service: {нормализованное имя:
    {"ai"/"ao"/"ch"/"width"}}; fallback_widths: {строка: мм}. Строка 48 и
    строки вне SPEC["rows_order"] не читаются — данные старых книг молча
    игнорируются.
    """
    insts = []
    idx = 0
    for r in SPEC["rows_order"]:
        if r not in rows:
            continue
        nm, qty = rows[r]
        if qty <= 0:
            continue
        key = norm_name(nm)
        svc = service.get(key, {})
        is_sep = d13 and r in SPEC["rows_separate"]
        spec_row = SPEC["rows"][r]
        kind = spec_row["kind"]

        cap_ai = cap_ao = 0
        an_dir = 0
        ch = 0
        if kind == "module":
            ai = svc.get("ai")
            ao = svc.get("ao")
            if ai is None and ao is None:
                cap_ai = ANALOG_CH_DEFAULT
            else:
                cap_ai = ai or 0
                cap_ao = ao or 0
            fam = FAM_TC if spec_row["family"] == "TC" else FAM_AI
        elif kind == "barrier":
            ch = svc.get("ch")
            if not ch:
                ch = BAR_CH_DEFAULT
            if spec_row["family"] in ("TC", "AI"):
                an_dir = DIR_AI_AO if spec_row.get("direction") == "AI_AO" else DIR_AI
            fam = {"TC": FAM_TC, "AI": FAM_AI, "DIO": FAM_DIO}[spec_row["family"]]
        elif kind == "mux":
            ch = 0                      # параллельная съёмка: 0 каналов
            fam = 0
        else:
            fam = 0
            ch = 0

        length = svc.get("width")
        if not length:
            length = fallback_widths.get(r, 0)

        for _ in range(qty):
            idx += 1
            insts.append(Inst(idx, r, nm, float(length or 0), ch, fam,
                              kind == "barrier", kind == "mux", is_sep,
                              cap_ai, cap_ao, an_dir))
    return insts


def is_mux_owner(inst):
    """AIO.1/AIO.3 с необязательным полным префиксом АРКС400."""
    name = norm_name(inst.name)
    manufacturer = norm_name(
        SPEC["rows"][47]["optional_manufacturer_prefix"])
    if name.startswith(manufacturer):
        name = name[len(manufacturer):]
    return any(name.startswith(norm_name(prefix))
               for prefix in SPEC["rows"][47]["co_located_with"])


def distribute(insts, fam, dir_type, warns):
    """РаспределитьАналоговыеБарьеры(fam, dirType) — зеркало проходов 1, 2, 4."""
    if not insts:
        return None

    bars = [x for x in insts
            if x.is_bar and not x.is_sep and x.fam == fam
            and x.an_dir == dir_type and x.owner == 0]

    if dir_type == DIR_AI_AO:
        group_name = "AI/AO"
    elif fam == FAM_TC:
        group_name = "TC/RTD"
    else:
        group_name = "AI, включая RTD>AI"

    pool = []
    for x in insts:
        if x.is_bar or x.is_mux or x.is_sep:
            continue
        if dir_type == DIR_AI_AO:
            if x.fam == FAM_AI:
                cap = x.cap_ai + x.cap_ao
            elif x.fam == FAM_TC:
                cap = x.cap_ao
            else:
                cap = 0
        elif x.fam == fam:
            cap = x.cap_ai
        else:
            cap = 0
        if cap > 0:
            pool.append([x, cap, 0, 0])   # [модуль, ёмкость, used, cnt]

    if not bars:
        return None
    if not pool:
        warns.append("%s: у модулей нет подходящих каналов. Барьеры (%d шт.) "
                     "будут размещены отдельно." % (group_name, len(bars)))
        return None

    total_need = sum(b.ch for b in bars)
    total_cap = 0
    for entry in pool:
        mi = entry[0]
        old_ai = 0
        old_cnt = 0
        for x in insts:
            if x.owner == mi.idx:
                if dir_type == DIR_AI_AO:
                    # P0-1: только проход 2 (строка 51); мультиплексор
                    # (строка 47, fam=0, an_dir=0) в oldAI не входит.
                    count_old = (x.fam == FAM_AI and x.an_dir == DIR_AI)
                else:
                    count_old = (x.fam == fam and x.an_dir == dir_type)
                if count_old:
                    old_ai += x.ch
                    old_cnt += 1
        if dir_type == DIR_AI_AO and old_ai > mi.cap_ai:
            old_ai = mi.cap_ai
        entry[2] = old_ai
        entry[3] = old_cnt
        total_need += old_ai
        total_cap += entry[1]

    # Сортировка барьеров по каналам по убыванию (устойчивая — как сортировка
    # вставками в VBA: равные каналы не меняют порядок).
    bars_sorted = sorted(bars, key=lambda b: -b.ch)

    for b in bars_sorted:
        ch = b.ch
        best = -1
        best_score = 1e30
        for k in range(len(pool)):
            if pool[k][1] - pool[k][2] >= ch:
                score = (pool[k][2] + ch) / pool[k][1]
                better = False
                if best < 0:
                    better = True
                elif score < best_score - EPS:
                    better = True
                elif abs(score - best_score) <= EPS:
                    if pool[k][3] < pool[best][3]:
                        better = True
                    elif (pool[k][3] == pool[best][3]
                          and pool[k][1] > pool[best][1]):
                        better = True
                if better:
                    best = k
                    best_score = score
        if best < 0:
            best_score = 1e30
            for k in range(len(pool)):
                score = (pool[k][2] + ch) / pool[k][1]
                if score < best_score:
                    best = k
                    best_score = score
        b.owner = pool[best][0].idx
        pool[best][2] += ch
        pool[best][3] += 1

    overflow = sum(max(0, e[2] - e[1]) for e in pool)
    result = {"total_need": total_need, "total_cap": total_cap,
              "overflow": overflow, "used": [e[2] for e in pool],
              "pool": [(e[0].idx, e[1]) for e in pool]}
    if overflow > 0:
        warns.append("%s: учтено барьеров на %d кан.; ёмкость модулей — %d кан. "
                     "Превышение по отдельным модулям: %d кан. Размещение "
                     "выполнено условно; проверьте количество модулей и "
                     "распределение каналов."
                     % (group_name, total_need, total_cap, overflow))
    return result


def distribute_mux(insts, warns):
    """РаспределитьМультиплексоры — зеркало прохода 3 (0 каналов, привязка)."""
    if not insts:
        return None
    mods = [x for x in insts
            if not x.is_sep and not x.is_bar and not x.is_mux
            and is_mux_owner(x)]
    muxes = [x for x in insts
             if x.is_mux and not x.is_sep and x.owner == 0]
    if not muxes:
        return None
    if not mods:
        warns.append("Мультиплексоры (строка 47, %d шт.): нет аналоговых "
                     "модулей семейств AIO.1/AIO.3, к которым можно "
                     "привязать съёмку. Добавьте модуль одного из этих "
                     "семейств; мультиплексоры размещены одиночными "
                     "элементами." % len(muxes))
        return None                      # VBA: Exit For — без предупреждений на каждый

    cnt = {}
    ln = {}
    for m in mods:
        cnt[m.idx] = 0
        ln[m.idx] = 0.0
    for mx in muxes:
        best = mods[0]
        for m in mods[1:]:
            if cnt[m.idx] < cnt[best.idx]:
                best = m
            elif cnt[m.idx] == cnt[best.idx]:
                if ln[m.idx] < ln[best.idx] - EPS:
                    best = m
                elif (abs(ln[m.idx] - ln[best.idx]) <= EPS
                      and m.idx < best.idx):
                    best = m
        mx.owner = best.idx
        cnt[best.idx] += 1
        ln[best.idx] += mx.length
    return {"owners": {mx.idx: mx.owner for mx in muxes}}


def run_simulation(d13, rows, service, fallback_widths):
    """Полный прогон аналоговой части: проходы 1–4 + построение экземпляров."""
    insts = build_instances(d13, rows, service, fallback_widths)
    warns = []
    res1 = res2 = res4 = None
    if not d13:
        res1 = distribute(insts, FAM_TC, DIR_AI, warns)
        res2 = distribute(insts, FAM_AI, DIR_AI, warns)
    distribute_mux(insts, warns)
    if not d13:
        res4 = distribute(insts, FAM_AI, DIR_AI_AO, warns)
    return insts, warns, {"pass1": res1, "pass2": res2, "pass4": res4}


# ---------------------------------------------------------------------------
# Чтение Example.xlsm (только чтение; листы и значения не меняются)
# ---------------------------------------------------------------------------

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _sheet_map(z):
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    relmap = {rel.get("Id"): rel.get("Target") for rel in rels}
    out = {}
    for sh in wb.find("{%s}sheets" % NS_M):
        target = relmap[sh.get("{%s}id" % NS_R)]
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")
        out[sh.get("name")] = target
    return out


def _sheet_cells(z, path):
    """{адрес: значение} листа: общие строки разрешены, формулы — кэш <v>."""
    sst = []
    try:
        sroot = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in sroot:
            sst.append("".join(t.text or ""
                               for t in si.iter("{%s}t" % NS_M)))
    except KeyError:
        pass
    root = ET.fromstring(z.read(path))
    out = {}
    for c in root.iter("{%s}c" % NS_M):
        v = c.find("{%s}v" % NS_M)
        if v is None or v.text is None:
            continue
        val = v.text
        if c.get("t") == "s":
            try:
                val = sst[int(val)]
            except (ValueError, IndexError):
                continue
        out[c.get("r")] = val
    return out


def _num(val):
    """Число из ячейки Service или None (дробные и не-числа — не годятся)."""
    if val is None:
        return None
    try:
        f = float(str(val).replace(",", "."))
    except ValueError:
        return None
    if f != f or f in (float("inf"), float("-inf")):
        return None
    return f


def read_workbook(book):
    """(D13, {строка: (имя, количество)}, {имя: ai/ao/ch/width}) — только чтение."""
    z = zipfile.ZipFile(str(book))
    sheets = _sheet_map(z)
    s1 = _sheet_cells(z, sheets["1"])

    d13 = str(s1.get("D13", "")).strip().upper() == "YES"
    rows = {}
    for r in range(26, 57):
        name = s1.get("C%d" % r)
        qty = _num(s1.get("D%d" % r))
        if name and qty is not None and qty == int(qty):
            rows[r] = (str(name), int(qty))

    svc_sheet = _sheet_cells(z, sheets["Service"])
    last = max((int(re.match(r"[A-Z]+(\d+)", k).group(1))
                for k in svc_sheet), default=0)
    service = {}
    for r in range(1, last + 1):
        cat = norm_name(str(svc_sheet.get("D%d" % r) or ""))
        nm = svc_sheet.get("E%d" % r)
        if not nm:
            continue
        key = norm_name(str(nm))
        entry = service.setdefault(key, {})
        f = _num(svc_sheet.get("F%d" % r))
        h = _num(svc_sheet.get("H%d" % r))
        if cat == SVC_CAT_AI and f is not None and f <= MAX_LONG \
                and "ai" not in entry:
            entry["ai"] = int(f)
        elif cat == SVC_CAT_AO and f is not None and f <= MAX_LONG \
                and "ao" not in entry:
            entry["ao"] = int(f)
        if f is not None and f == int(f) and 0 < f <= MAX_LONG \
                and "ch" not in entry:
            entry["ch"] = int(f)
        if h is not None and h > 0 and "width" not in entry:
            entry["width"] = h
    z.close()
    return d13, rows, service


# ---------------------------------------------------------------------------
# Вывод проверок
# ---------------------------------------------------------------------------


def check(label, got, want):
    """got — из кода, want — из доков/зеркала (в выводе это подписано)."""
    global CHECKS
    CHECKS += 1
    ok = got == want
    print(("ok   " if ok else "FAIL ") + label)
    if not ok:
        print("       код: %s" % (got,))
        print("       доки/зеркало: %s" % (want,))
        FAILS.append(label)


# ---------------------------------------------------------------------------
# --check: доменная модель Module1.bas
# ---------------------------------------------------------------------------


def row48_hits(text):
    """Все упоминания строки 48; законный «48» — арифметика цифр AscW."""
    hits = []
    forbidden = ((r"tDS-718", "tDS-718", re.I),
                 (r"Конвертер", "«Конвертер»", 0),
                 (r"RS-485", "RS-485", 0),
                 (r"Ethernet", "Ethernet", 0),
                 (r"47\s*[,–-]\s*48", "«47, 48»", 0))
    for i, line in enumerate(text.split("\r\n"), 1):
        for pat, what, flags in forbidden:
            if re.search(pat, line, flags):
                hits.append("%d: %s — %s" % (i, what, line.strip()[:70]))
        if re.search(r"\b48\b", line) \
                and not re.search(r"AscW\(.*\)\s*-\s*48", line):
            hits.append("%d: «48» — %s" % (i, line.strip()[:70]))
    return hits


def check_model(text):
    check("ROWS_MUX == \"47\" (строка 48 удалена)",
          bas_string_const("ROWS_MUX"), "47")

    want_sep = ",".join(str(r) for r in SPEC["rows_separate"])
    check("ROWS_SEPARATE == SPEC: строки 47 и 48 не входят в ROWS_SEPARATE",
          bas_string_const("ROWS_SEPARATE"), want_sep)

    rows = bas_array("defRows")
    check("defRows == SPEC rows_order (27–37, 47, 49–55; 48 нет)",
          rows, SPEC["rows_order"])

    lens = bas_array("defLensFallback")
    check("defRows и defLensFallback соразмерны (параллельные массивы)",
          len(lens) if lens is not None else None,
          len(rows) if rows is not None else None)

    check("Module1.bas: ноль упоминаний строки 48 (конвертер RS-485/Ethernet)",
          row48_hits(text), [])

    check("MUX_CH_DEFAULT удалён: каналы мультиплексора не читаются",
          "MUX_CH_DEFAULT" in text, False)
    check("ветка «ElseIf isMux» чтения каналов удалена",
          bool(re.search(r"(?m)^\s*ElseIf isMux\b", text)), False)
    check("мультиплексор привязывается к владельцу (mAnalogOwner(i) = mods(best))",
          "mAnalogOwner(i) = mods(best)" in text, True)
    mux = SPEC["rows"][47]
    check("MUX owner prefixes AIO.1/AIO.3 == Module1.bas",
          [bas_string_const("MUX_OWNER_PREFIX_AIO1"),
           bas_string_const("MUX_OWNER_PREFIX_AIO3")],
          mux["co_located_with"])
    check("MUX optional manufacturer prefix == Module1.bas",
          bas_string_const("MUX_OWNER_MANUFACTURER_PREFIX"),
          mux["optional_manufacturer_prefix"])
    owner_start = text.find("Private Function ЭтоДопустимыйВладелецМультиплексора(")
    owner_end = text.find("End Function", owner_start)
    owner_code = text[owner_start:owner_end] if owner_start >= 0 and owner_end >= 0 else ""
    check("Module1 normalizes name and checks both mux-owner prefixes",
          ("НормИмяService(nm)" in owner_code and
           "MUX_OWNER_MANUFACTURER_PREFIX" in owner_code and
           "MUX_OWNER_PREFIX_AIO1" in owner_code and
           "MUX_OWNER_PREFIX_AIO3" in owner_code), True)
    mux_start = text.find("Private Sub РаспределитьМультиплексоры()")
    mux_end = text.find("End Sub", mux_start)
    mux_code = text[mux_start:mux_end] if mux_start >= 0 and mux_end >= 0 else ""
    check("mux candidate loop uses the restricted model-name predicate",
          "ЭтоДопустимыйВладелецМультиплексора(mName(i))" in mux_code, True)
    check("mux candidate loop does not accept all TC/AI families",
          "mFam(i) = FAM_TC Or mFam(i) = FAM_AI" in mux_code, False)
    check("строка 47 не в ROWS_SEPARATE: шкаф «S» не зависит от D13",
          47 in [int(x) for x in (bas_string_const("ROWS_SEPARATE") or "").split(",")],
          False)
    check("сирота-мультиплексор: предупреждение в коде есть",
          "нет аналоговых модулей" in text, True)
    check("ошибка 38 снята: vbObjectError + 38 отсутствует",
          "vbObjectError + 38" in text, False)

    rail = SPEC["rail_constraints"]["clu22"]
    rail_class = "|" + "|".join(rail["models"]) + "|"
    check("RAIL_CLASS_CLU22 == SPEC (точные варианты AIO.2.32)",
          bas_string_const("RAIL_CLASS_CLU22"), rail_class)
    check("CLU22_RAIL_PENALTY == SPEC", bas_const("CLU22_RAIL_PENALTY"),
          str(rail["penalty"]))
    check("CLU22 priority SPEC: after P410 KDI/KDO, before ordinary modules",
          rail["priority"],
          "place after P410-reserved KDI/KDO, before DIO and other ordinary modules")
    check("CLU22-класс назначается экземпляру по имени",
          "mIsClu22(idx) = ЭтоCLU22(nm)" in text, True)
    check("rail-budget SPEC: D18 отдельно для каждого шкафа",
          (SPEC["rail_constraints"]["limit_cell"],
           SPEC["rail_constraints"]["per_cabinet"]), ("D18", True))

    budget_start = text.find("Private Function ДопустимБюджетРеек(")
    budget_end = text.find("\nEnd Function", budget_start)
    budget_code = (text[budget_start:budget_end]
                   if budget_start >= 0 and budget_end >= 0 else "")
    budget_code = budget_code.replace("\r\n", "\n")
    rail_budget_ok = (
        "If rCab(i) = cabId Then" in budget_code and
        "If rUsed(i) > PLAN_EPS Then activeRails = activeRails + 1" in budget_code and
        "If rClu22(i) Then clu22Rails = clu22Rails + 1" in budget_code and
        "If rUsed(ri) <= PLAN_EPS Then activeRails = activeRails + 1" in budget_code and
        "If addClu22 And Not rClu22(ri) Then" in budget_code and
        bool(re.search(
            r"activeRails\s*\+\s*clu22Rails\s*\*\s*CLU22_RAIL_PENALTY\s*"
            r"<=\s*gRailsTotal", budget_code)))
    check("VBA counts active rails + one penalty per distinct CLU22 rail",
          rail_budget_ok, True)
    final_budget_guard = bool(re.search(
        r"activeRails\s*\+\s*clu22Rails\s*\*\s*CLU22_RAIL_PENALTY\s*>\s*_?\s*"
        r"gRailsTotal\s+Then[\s\S]*?vbObjectError \+ 84", text))
    check("финальная проверка rail-budget (код 84)", final_budget_guard, True)
    check("CLU22-модуль отмечает занятую рейку",
          "If mIsClu22(idx) Then rClu22(ri) = True" in text, True)

    main_start = text.find("Public Sub СоздатьКонфигуратор")
    main_end = text.find("\nEnd Sub", main_start)
    main = text[main_start:main_end] if main_start >= 0 and main_end >= 0 else ""

    def call_position(name):
        match = re.search(r"(?m)^[ \t]*" + re.escape(name) + r"(?=\s|$)", main)
        return match.start() if match else -1

    special_pos = call_position("РазместитьCLU22Модули")
    p410_calls = [m.start() for m in re.finditer(
        r"(?m)^[ \t]*ЗакрепитьРелеЗаКонтроллером\b", main)]
    p410_next = main.find("Next c", p410_calls[-1]) if p410_calls else -1
    p410_end_if = main.find("End If", p410_next) if p410_next >= 0 else -1
    p410_block = main[p410_calls[0]:special_pos] if p410_calls and special_pos >= 0 else ""
    p410_before_clu22 = (
        len(p410_calls) == 2 and
        "c, TYP_DI, DI_PER_CTRL" in p410_block and
        "c, TYP_DO, DO_PER_CTRL" in p410_block and
        p410_calls[-1] < p410_next < p410_end_if < special_pos)
    check("P410 KDI/KDO placement completes before CLU22",
          p410_before_clu22, True)
    later_positions = [call_position(name) for name in (
        "РазместитьГруппуDIO", "РазместитьАналоговуюГруппу",
        "РазместитьОдиночный")]
    check("CLU22 remains before DIO, ordinary analog groups and singles",
          special_pos >= 0 and all(pos > special_pos for pos in later_positions),
          True)

    pat_p0 = (r"countOld = \(mIsBar\(i\) And mFam\(i\) = FAM_AI And _\r\n"
              r"\s+mAnDir\(i\) = DIR_AI\)")
    check("P0-1: oldAI считает только барьеры прохода 2 "
          "(строка 51: mIsBar+FAM_AI+DIR_AI)",
          bool(re.search(pat_p0, text)), True)
    check("P0-1: в countOld нет «Or mIsMux» (мультиплексор исключён)",
          bool(re.search(r"countOld = [^\r\n]*Or mIsMux", text)), False)
    check("P0-1: oldAI ограничен mCapAI модуля",
          bool(re.search(r"(?m)^\s*If oldAI > mCapAI\(mods\(k\)\) Then", text)),
          True)

    check("реестр X10_DOUBLING: комментарий INTENTIONAL над ADDR_NAMUR_DI",
          "INTENTIONAL: X10 is doubled because each DIO module requires both "
          "the DI signal" in text, True)
    check("реестр B18_D18_SILENT: комментарий INTENTIONAL над чтением D18",
          "INTENTIONAL: B18/D18 are handled silently by design" in text, True)


def check_golden(book):
    """Золотой пример: симуляция проходов 1–4 на данных Example.xlsm."""
    g = SPEC["golden"]
    if not Path(book).is_file():
        check("золотой пример: %s существует" % Path(book).name, False, True)
        return
    d13, rows, service = read_workbook(book)
    fallback = dict(zip(bas_array("defRows") or [],
                        bas_array("defLensFallback") or []))
    insts, warns, res = run_simulation(d13, rows, service, fallback)
    by_idx = {x.idx: x for x in insts}

    check("золотой: D13=No в книге", d13, False)
    check("золотой: строка 48 игнорируется (D48=%s в книге, экземпляров нет)"
          % rows.get(48, (None, 0))[1],
          [x.idx for x in insts if x.row == 48], [])

    muxes = [x for x in insts if x.row == 47]
    check("золотой: мультиплексоров 4 (D47)", len(muxes), g["mux_qty"])
    owners = [x.owner for x in muxes]
    check("золотой: все 4 привязаны к модулям (owner > 0)",
          [o > 0 for o in owners], [True] * g["mux_qty"])
    check("золотой: владельцы — только модели AIO.1/AIO.3",
          [is_mux_owner(by_idx[o]) for o in owners if o > 0],
          [True] * g["mux_qty"])
    check("золотой: съёмки не набиваются на один модуль (баланс)",
          max(Counter(owners).values()) if owners else 0, 1)

    res4 = res["pass4"]
    check("золотой: пул AI/AO — %d каналов" % g["pool_channels"],
          res4["total_cap"] if res4 else None, g["pool_channels"])
    check("золотой: потребность — %d (5 + 50 + 0)" % g["demand_channels"],
          res4["total_need"] if res4 else None, g["demand_channels"])
    check("золотой: переполнение 0",
          res4["overflow"] if res4 else None, g["overflow"])
    check("золотой: предупреждений 0", warns, [])


# ---------------------------------------------------------------------------
# --check: зеркала и обещания README (бывшие check-sync.py / check-readme-map.py)
# ---------------------------------------------------------------------------


def const_value(text):
    """Значение константы для сравнения: bool для True/False, иначе Decimal."""
    if text in ("True", "False"):
        return text == "True"
    return Decimal(text)


def check_numbers():
    """Module1.bas ⇄ зеркала: параметры, продублированные вручную."""
    pairs = [
        ("PLAN_EPS", PLAN_SPEC, "EPS"),
        ("PLAN_NODE_LIMIT", PLAN_SPEC, "NODE_LIMIT"),
        ("PLAN_SEARCH_BLOCK_LIMIT", PLAN_SPEC, "SEARCH_BLOCK_LIMIT"),
        ("CLU22_RAIL_PENALTY", PLAN_SPEC, "CLU22_RAIL_PENALTY"),
        ("MAX_LONG", PARSE_SPEC, "MAX_LONG"),
        ("PLAN_EPS", PARSE_SPEC, "PLAN_EPS"),
    ]
    for bas_name, mirror, mirror_name in pairs:
        got = bas_const(bas_name)
        want = py_const(mirror, mirror_name)
        label = ("%s (Module1.bas) == %s (%s)" %
                 (bas_name, mirror_name, mirror.relative_to(ROOT)))
        if got is None:
            check(label, "<константа не найдена>", want)
        elif want is None:
            check(label, got, "<константа не найдена>")
        else:
            check(label, Decimal(got), Decimal(want))


def check_readme_constants():
    """Значения констант, обещанные README («`ИМЯ` = N»), ↔ Module1.bas."""
    found = sorted(set(re.findall(
        r"`([A-Z][A-Z0-9]*_[A-Z0-9_]+)`\s*=\s*(True|False|[0-9][0-9.]*)",
        readme())))
    if not found:
        check("README называет константы как «`ИМЯ` = N»",
              "<ни одной>", "<хотя бы одна>")
        return
    for name, value in found:
        got = bas_const(name)
        check("README: `%s` = %s == Module1.bas" % (name, value),
              const_value(got) if got is not None else "<нет такой константы>",
              const_value(value))


def readme_rows():
    """Набор строк листа «1» из таблицы «| Строки | Что | …»."""
    lines = readme().splitlines()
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


def readme_fallback():
    """Таблица «строка → мм» из строки про defLensFallback: {row: width}."""
    m = re.search(r"\(`defLensFallback`\), строка → мм:(.*?)(?:\n\n|\Z)",
                  readme(), re.S)
    if m is None:
        return None
    table = {}
    for lo, hi, width in re.findall(r"(\d+)(?:\.\.(\d+))?=(\d+)", m.group(1)):
        for row in range(int(lo), int(hi or lo) + 1):
            table[row] = int(width)
    return table


def check_rows_and_widths():
    rows = bas_array("defRows")
    fallback = bas_array("defLensFallback")
    doc_rows = readme_rows()
    doc_fallback = readme_fallback()

    if rows is None or doc_rows is None:
        check("defRows (Module1.bas) == таблица «Строки» в README",
              rows, doc_rows)
    else:
        check("defRows (Module1.bas) == таблица «Строки» в README",
              sorted(rows), sorted(doc_rows))

    if fallback is None or rows is None or doc_fallback is None:
        check("defLensFallback (Module1.bas) == «Запасные ширины» в README",
              fallback, doc_fallback)
        return
    got = dict(zip(rows, fallback))
    check("defLensFallback (Module1.bas) == «Запасные ширины» в README",
          got, doc_fallback)


def as_ranges(nums):
    """[10, 11, 12, 15] → «10–12, 15»: расхождение видно с одного взгляда."""
    out = []
    for n in sorted(nums):
        if out and out[-1][1] == n - 1:
            out[-1][1] = n
        else:
            out.append([n, n])
    return ", ".join(str(a) if a == b else "%d–%d" % (a, b) for a, b in out)


def readme_error_codes():
    """Номера из первого столбца таблицы раздела «Ошибки» README."""
    m = re.search(r"(?ms)^## Ошибки.*?\n(.*?)(?=^## |\Z)", readme())
    if m is None:
        return None
    nums = set()
    for line in m.group(1).splitlines():
        if not line.startswith("| ") or line.startswith("| N "):
            continue
        for tok in re.split(r"[,/]", line.split("|")[1].replace("*", "")):
            tok = tok.strip()
            span = re.fullmatch(r"(\d+)\s*[–-]\s*(\d+)", tok)
            if span:
                nums.update(range(int(span.group(1)), int(span.group(2)) + 1))
            elif tok.isdigit():
                nums.add(int(tok))
    return nums


def check_error_codes():
    code = {int(n) for n in re.findall(r"vbObjectError \+ (\d+)", bas_text())}
    doc = readme_error_codes()
    check("номера ошибок vbObjectError + N == таблица «Ошибки» в README",
          as_ranges(code), as_ranges(doc) if doc is not None else None)
    check("ошибка 38 (мультиплексор без модулей) снята из README",
          38 in (doc or set()), False)


def readme_map_names():
    """Имена процедур из блока «Карта этапов → процедур:» README."""
    m = re.search(r"Карта этапов → процедур:\n(.*?)\n\n", readme(), re.S)
    if not m:
        return None
    named = []
    for segment in m.group(1).split("·"):
        if "—" not in segment:
            continue
        for name in segment.split("—", 1)[1].split(","):
            name = name.strip().rstrip(".")
            if name:
                named.append(name)
    return named


def check_procedure_map():
    """Карта процедур README ↔ код (бывший check-readme-map.py, одностороняя)."""
    code = set(re.findall(r"(?m)^(?:Private\s+|Public\s+)?(?:Sub|Function)\s+([^\s(]+)",
                          bas_text()))
    named = readme_map_names()
    if named is None:
        check("README: блок «Карта этапов → процедур» найден", False, True)
        return
    missing = [n for n in named if n not in code]
    check("все имена карты процедур существуют в коде", missing, [])
    outside = sorted(code - set(named))
    print("     вне карты (служебные, допустимо): %d" % len(outside))


VBA_STR = r'(?:\"(?:[^\"]|\"\")*\"|ChrW\$?\(\d+\))'
VBA_TEST_CALL = re.compile(
    r"(?m)^\s*(ТестЧисла|ТестЦелого|ТестКоличества)\s+(%s(?:\s*&\s*%s)*)\s*,"
    r"\s*(-?MAX_LONG|-?\d+(?:\.\d+)?)\s*,\s*n\s*,\s*bad\s*$"
    % (VBA_STR, VBA_STR))
VBA_REZERV_CALL = re.compile(
    r"(?m)^\s*ТестРезерва\s+(%s(?:\s*&\s*%s)*)\s*,"
    r"\s*(-?\d+(?:\.\d+)?)\s*,\s*(True|False)\s*,\s*(True|False)\s*,"
    r"\s*(True|False)\s*,\s*n\s*,\s*bad\s*$"
    % (VBA_STR, VBA_STR))


def vba_string(expr):
    parts = re.findall(r'\"((?:[^\"]|\"\")*)\"|ChrW\$?\((\d+)\)', expr)
    return "".join(chr(int(code)) if code else lit.replace('""', '"')
                   for lit, code in parts)


def check_parse_vectors():
    """Векторы ТестРазбораЧисел (VBA) ↔ VECTORS/WRAP/KOL/REZERV parse-spec.py."""
    spec = runpy.run_path(str(PARSE_SPEC))
    top = spec["MAX_LONG"]
    py = {"ТестЧисла": Counter((s, float(w)) for s, w in spec["VECTORS"]),
          "ТестЦелого": Counter((s, float(w)) for s, w in spec["WRAP"]),
          "ТестКоличества": Counter((s, float(w)) for s, w in spec["KOL"]),
          "ТестРезерва": Counter((s, float(w), wt, wc, wo)
                                 for s, w, wt, wc, wo in spec["REZERV"])}
    vba = {"ТестЧисла": Counter(), "ТестЦелого": Counter(),
           "ТестКоличества": Counter(), "ТестРезерва": Counter()}
    for kind, expr, num in VBA_TEST_CALL.findall(bas_text()):
        want = {"MAX_LONG": top, "-MAX_LONG": -top}.get(num)
        vba[kind][(vba_string(expr),
                   float(num if want is None else want))] += 1
    for expr, num, wt, wc, wo in VBA_REZERV_CALL.findall(bas_text()):
        vba["ТестРезерва"][(vba_string(expr), float(num),
                            wt == "True", wc == "True", wo == "True")] += 1
    for kind, func, table in (("ТестЧисла", "ЧислоИзТекста", "VECTORS"),
                              ("ТестЦелого", "ИзвлечьЧисло", "WRAP"),
                              ("ТестКоличества", "КолИзЗначения", "KOL"),
                              ("ТестРезерва", "РезервДоля", "REZERV")):
        check("векторы %s: ТестРазбораЧисел (Module1.bas) == %s "
              "(tools/parse-spec.py)" % (func, table),
              sorted((vba[kind] - py[kind]).elements()),
              sorted((py[kind] - vba[kind]).elements()))


def readme_commands():
    m = re.search(r"## Проверки\n\n```sh\n(.*?)```", readme(), re.S)
    if m is None:
        return None
    return [line.strip() for line in m.group(1).splitlines() if line.strip()]


def ci_job(name):
    text = WORKFLOW.read_text(encoding="utf-8")
    m = re.search(r"(?ms)^  %s:[ \t]*\n(.*?)(?=^  \S|\Z)" % re.escape(name),
                  text)
    return m.group(1) if m else ""


def ci_commands():
    """Эталонные шаги CI — `run: python3 tools/…` джоба lint."""
    return re.findall(r"(?m)^\s*run:\s*(python3 tools/[\w.-]+\.py)",
                      ci_job("lint"))


def check_ci_matches_readme():
    doc = readme_commands()
    ci = ci_commands()
    if doc is None:
        check("раздел «Проверки» README == шаги CI", None, ci)
        return
    check("раздел «Проверки» README == шаги CI (тот же порядок)", ci, doc)


def run_tool(path, args=(), stdout_encoding="utf-8", extra_env=None):
    env = dict(os.environ, PYTHONIOENCODING=stdout_encoding)
    env.pop(NESTED_ENV, None)
    env.update(extra_env or {})
    proc = subprocess.run([sys.executable, str(path)] + list(args),
                          cwd=str(ROOT), env=env, capture_output=True)
    return (proc.returncode,
            proc.stdout.decode("utf-8", errors="replace"),
            proc.stderr.decode("utf-8", errors="replace"))


def check_all_commands():
    code, out, _err = run_tool(CHECK_ALL, ["--list"])
    if code != 0:
        return None
    return [line.strip() for line in out.splitlines() if line.strip()]


def check_ci_matches_check_all():
    check("шаги tools/check-all.py == шаги CI (тот же порядок)",
          ci_commands(), check_all_commands())


def check_tools_registered():
    """Каждый tools/*.py — шаг CI (кроме самого check-all.py)."""
    steps = ci_commands()
    registered = {Path(s.split()[-1]).name for s in steps}
    scripts = {p.name for p in TOOLS.glob("*.py")} - {CHECK_ALL.name}
    check("каждый tools/*.py — шаг CI (кроме самого check-all.py)",
          sorted(scripts - registered), [])
    check("шаги CI ссылаются на существующие tools/*.py",
          sorted(n for n in registered if not (TOOLS / n).is_file()), [])


def check_windows_job():
    runs = re.findall(r"(?m)^\s*run:\s*(.+?)\s*$", ci_job("windows"))
    check("джоб windows в CI запускает tools/check-all.py",
          runs, ["python tools/check-all.py"])


def check_sync_workflow():
    """CI-автосинхронизация: workflow есть и делает то, что обещает README."""
    text = SYNC_WORKFLOW.read_text(encoding="utf-8") \
        if SYNC_WORKFLOW.is_file() else ""
    check("sync-domain-spec.yml существует", bool(text), True)
    check("sync-domain-spec.yml: триггер pull_request по Module1.bas "
          "и tools/domain-spec.py",
          ("pull_request" in text and "Module1.bas" in text
           and "tools/domain-spec.py" in text), True)
    check("sync-domain-spec.yml: запускает --sync и [skip ci] в коммите",
          ("--sync" in text and "[skip ci]" in text), True)
    check("sync-domain-spec.yml: инструкция для форка на месте",
          "Run `python tools/domain-spec.py --sync` locally" in text, True)


def check_output_encoding():
    """Каждый tools/*.py переживает stdout в cp1252, как на Windows-pipe."""
    broken = []
    for path in sorted(TOOLS.glob("*.py")):
        args = ["--list"] if path.resolve() == CHECK_ALL.resolve() else []
        extra = {NESTED_ENV: "1"} if path.resolve() == SELF else None
        _code, _out, err = run_tool(path, args, "cp1252", extra)
        if "UnicodeEncodeError" in err:
            broken.append(path.name)
    check("вывод tools/*.py в pipe с cp1252 (как на Windows) — "
          "без UnicodeEncodeError", broken, [])


def tool_output(path):
    _code, out, err = run_tool(path)
    return out + err


def check_readme_tables_shape():
    """Каждая строка таблицы README начинается и кончается на «|»."""
    lines = readme().splitlines()
    fence = False
    tables, cur = [], []
    for no, line in enumerate(lines, 1):
        s = line.strip()
        if s.startswith("```"):
            fence = not fence
        if not fence and s.startswith("|"):
            cur.append((no, line))
            continue
        if cur:
            tables.append(cur)
            cur = []
        if fence or not s:
            continue
        if tables and no == tables[-1][-1][0] + 1 and s.endswith("|"):
            tables[-1].append((no, line))
    if cur:
        tables.append(cur)

    for tbl in tables:
        bad = [no for no, line in tbl
               if not line.strip().startswith("|")
               or not line.strip().endswith("|")]
        check("таблица README со строки %d: все строки замкнуты «|»"
              % tbl[0][0], [], bad)


def check_readme_counts():
    """Числа, обещанные README, против фактических результатов инструментов."""
    doc = readme()

    parse_out = tool_output(PARSE_SPEC)
    got = re.search(r"векторов:\s*(\d+)", parse_out)
    got = int(got.group(1)) if got else None
    lines = doc.splitlines()
    hits = [(i, m.group(0), int(m.group(1)))
            for i, line in enumerate(lines, 1)
            for m in re.finditer(r"(\d+)\s+(?:тестовых\s+)?вектор\w*", line)]
    if not hits:
        check("README называет число векторов («N векторов»)",
              "<ни одного>", "<хотя бы одно>")
    for no, phrase, need in hits:
        check("«%s» в README (строка %d) == счётчик parse-spec.py"
              % (phrase, no), got, need)

    m = re.search(r"все\s+(\d+)\s+(?:имя|имени|имён)", doc)
    need = int(m.group(1)) if m else None
    named = readme_map_names() or []
    check("«все N имён» в README == карта процедур README", need, len(named))

    m = re.search(r"(\d+)\s+логических\s+строк", doc)
    if m:
        lint_out = tool_output(TOOLS / "vba-lint.py")
        got = re.search(r"== Module1\.bas ==.*?\(логических строк (\d+)\)",
                        lint_out, re.S)
        check("«N логических строк» в README == счётчик vba-lint.py",
              int(got.group(1)) if got else None, int(m.group(1)))
    else:
        print("     «N логических строк» README не обещает — сверять нечего")


RELEASE_MENTION = re.compile(
    r"(?<![А-Яа-яЁёA-Za-z])релиз\w*"
    r"|(?<![А-Яа-яЁёA-Za-z])тег\w*"
    r"|\btag\b|SemVer|keepachangelog|Keep\s+a\s+Changelog"
    r"|releases/tag|/compare/|v\d+\.\d+", re.I)


def check_no_release_mentions():
    texts = [("README.md", readme())]
    if AGENTS.is_file():
        texts.append(("AGENTS.md", AGENTS.read_text(encoding="utf-8")))
    hits = ["%s: «%s»" % (name, m.group(0))
            for name, text in texts
            for m in RELEASE_MENTION.finditer(text)]
    check("выпуск отложен: README и AGENTS.md без упоминаний выпусков",
          hits, [])


def check_lint_catalog():
    """«Каталог E01–EN / W01–WN» в README ↔ правила в докстринге линтера."""
    lint = (TOOLS / "vba-lint.py").read_text(encoding="utf-8")
    parts = lint.split('\"\"\"')
    doc = parts[1] if len(parts) > 1 else ""
    top = {}
    for letter in ("E", "W"):
        nums = [int(n) for n in re.findall(r"\b%s(\d{2})\b" % letter, doc)]
        top[letter] = max(nums) if nums else 0
    got = "E01–E%02d / W01–W%02d" % (top["E"], top["W"])
    m = re.search(r"Каталог\s*(E\d+–E\d+\s*/\s*W\d+–W\d+)", readme())
    check("каталог правил линтера == «Каталог …» в README",
          got, m.group(1) if m else "<в README не назван>")


def check_precommit_hook():
    hook = HOOK.read_text(encoding="utf-8") if HOOK.is_file() else ""
    check(".githooks/pre-commit запускает tools/vba-lint.py",
          "tools/vba-lint.py" in hook, True)
    check("README описывает установку хука (`core.hooksPath .githooks`)",
          bool(re.search(r"core\.hooksPath\s+\.githooks", readme())), True)


def check_agents_doc():
    text = AGENTS.read_text(encoding="utf-8") if AGENTS.is_file() else ""
    check("AGENTS.md существует и зовёт на tools/check-all.py",
          bool(text) and "tools/check-all.py" in text, True)
    check("AGENTS.md описывает чтение Module1.bas в cp1251 через iconv",
          "iconv" in text and "cp1251" in text, True)


# ---------------------------------------------------------------------------
# Команды CLI
# ---------------------------------------------------------------------------


def cmd_check(book):
    global CHECKS, FAILS
    print("== domain-spec: доменная модель, зеркала и обещания README ==")
    text = bas_text()

    print("-- Module1.bas: доменная модель (SPEC)")
    check_model(text)

    print("-- золотой пример Example.xlsm (симуляция проходов 1–4)")
    check_golden(book)

    print("-- константы Module1.bas ↔ tools/*-spec.py")
    check_numbers()
    print("-- константы, названные в README ↔ Module1.bas")
    check_readme_constants()
    print("-- таблицы строк и ширин Module1.bas ↔ README")
    check_rows_and_widths()
    check_readme_tables_shape()
    print("-- карта процедур README ↔ код")
    check_procedure_map()
    print("-- номера ошибок Module1.bas ↔ README")
    check_error_codes()
    print("-- векторы разбора: ТестРазбораЧисел (VBA) ↔ tools/parse-spec.py")
    check_parse_vectors()
    print("-- состав проверок README ↔ CI ↔ tools/check-all.py")
    check_ci_matches_readme()
    check_ci_matches_check_all()
    check_tools_registered()
    check_windows_job()
    check_sync_workflow()
    print("-- счётчики README ↔ результаты инструментов")
    check_readme_counts()
    check_lint_catalog()
    print("-- отложенный выпуск, AGENTS.md и локальный хук")
    check_no_release_mentions()
    check_agents_doc()
    check_precommit_hook()
    if not os.environ.get(NESTED_ENV):
        print("-- вывод инструментов в не-UTF-8 pipe (Windows)")
        check_output_encoding()

    print("\nпроверок: %d, расхождений: %d" % (CHECKS, len(FAILS)))
    if FAILS:
        print("FAIL domain-spec: %s" % ", ".join(FAILS))
        return 1
    print("domain-spec: модель, зеркала и README сходятся")
    return 0


def widths_sentence(rows, lens):
    """«Запасные ширины …»: одинаковые ширины соседних строк сворачиваются."""
    segs = []
    i = 0
    while i < len(rows):
        j = i
        while (j + 1 < len(rows) and rows[j + 1] == rows[j] + 1
               and lens[j + 1] == lens[i]):
            j += 1
        segs.append("%d=%d" % (rows[i], lens[i]) if i == j
                    else "%d..%d=%d" % (rows[i], rows[j], lens[i]))
        i = j + 1
    return ("Запасные ширины (`defLensFallback`), строка → мм: "
            + ", ".join(segs) + ".")


def rows_range(rows):
    """[27..37, 47, 49..55] → «27–37, 47, 49–55» (тире как в README)."""
    runs = []
    for r in rows:
        if runs and runs[-1][1] == r - 1:
            runs[-1][1] = r
        else:
            runs.append([r, r])
    return ", ".join(str(a) if a == b else "%d–%d" % (a, b)
                     for a, b in runs)


def replace_block(text, begin, end, content):
    """Заменить содержимое между маркерами (маркеры остаются)."""
    i = text.find(begin)
    j = text.find(end, i + len(begin)) if i >= 0 else -1
    if i < 0 or j < 0:
        raise ValueError("маркеры не найдены: %s … %s" % (begin[:40], end))
    return text[:i + len(begin)] + content + text[j:]


def cmd_sync(book):
    """Идемпотентно: блоки README, книга (check-example --sync), затем --check."""
    rows = bas_array("defRows")
    lens = bas_array("defLensFallback")
    if rows is None or lens is None or len(rows) != len(lens):
        print("FAIL sync: defRows/defLensFallback не разобраны или не соразмерны")
        return 1

    with open(str(README), "r", encoding="utf-8", newline="") as fh:
        doc = fh.read()
    try:
        new = replace_block(doc, WIDTHS_BEGIN, WIDTHS_END,
                            "\n" + widths_sentence(rows, lens) + "\n")
        new = replace_block(new, ROWS_BEGIN, ROWS_END, rows_range(rows))
    except ValueError as exc:
        print("FAIL sync: %s" % exc)
        print("       маркеры domain-spec:* должны быть в README — верните "
              "их вручную (см. историю README)")
        return 2

    if new != doc:
        with open(str(README), "w", encoding="utf-8", newline="") as fh:
            fh.write(new)
        print("sync: README.md обновлён — помеченные блоки перегенерированы "
              "из Module1.bas")
    else:
        print("sync: README.md уже синхронен — изменений нет")

    # Книга: тот же --sync, что и у check-example.py — Module1.bas в
    # vbaProject.bin (листы и значения не меняются). Идемпотентен: если
    # книга уже совпадает с Module1.bas, sync_book её не трогает.
    sys.stdout.flush()          # порядок строк в pipe/CI-логах — как в консоли
    ce = subprocess.run([sys.executable, str(TOOLS / "check-example.py"),
                         "--sync", str(book)], cwd=str(ROOT))
    if ce.returncode != 0:
        print("FAIL sync: check-example.py --sync — код %d" % ce.returncode)
        return ce.returncode
    return cmd_check(book)


# ---------------------------------------------------------------------------
# --test: симуляция проходов 1–4 (чистый Python)
# ---------------------------------------------------------------------------

SVC_TEST = {
    "AIO.1.16/2.CLU2": {"ai": 16, "ao": 2, "width": 165.0},
    "AIO.2.32/2.CLU22": {"ai": 32, "ao": 2, "width": 170.0},
    "AIO.1.00/2.CLU2": {"ai": 0, "ao": 2, "width": 165.0},
    "AIO.3.12/6.CLU2": {"ai": 12, "ao": 6, "width": 174.0},
    "ЛПА-350-110": {"ch": 1, "width": 13.0},
    "БИ-004-Б": {"ch": 1, "width": 23.0},
    "ЛПА-151-111": {"ch": 1, "width": 23.0},
    "ЛПА-310-100": {"ch": 1, "width": 13.0},
    "TREI S240HC-0": {"width": 112.0},
}
# Ключи — в нормализованном виде: build_instances ищет Service по norm_name
# (регистр и пробелы не важны — зеркало НормИмяService).
SVC_TEST = {norm_name(k): v for k, v in SVC_TEST.items()}


def scen_rows(mod28=0, mod29=0, mod31=0, mod32=0, mux=0,
              r49=0, r50=0, r51=0, r52=0, row48=0):
    rows = {}
    if mod28:
        rows[28] = ("AIO.3.12/6.CLU2", mod28)
    if mod29:
        rows[29] = ("AIO.2.32/2.CLU22", mod29)
    if mod31:
        rows[31] = ("AIO.1.16/2.CLU2", mod31)
    if mod32:
        rows[32] = ("AIO.1.00/2.CLU2", mod32)
    if mux:
        rows[47] = ("TREI S240HC-0", mux)
    if r49:
        rows[49] = ("ЛПА-350-110", r49)
    if r50:
        rows[50] = ("БИ-004-Б", r50)
    if r51:
        rows[51] = ("ЛПА-151-111", r51)
    if r52:
        rows[52] = ("ЛПА-310-100", r52)
    if row48:
        rows[48] = ("tDS-718 CR", row48)
    return rows


def _fallback_from_bas():
    return dict(zip(bas_array("defRows") or [],
                    bas_array("defLensFallback") or []))


def _sim(d13, rows):
    return run_simulation(d13, rows, SVC_TEST, _fallback_from_bas())


def t_p0_mixed_fits():
    """P0-1: проход 2 = 1 канал + строка 52 = 17 → 18/18, без предупреждений."""
    _insts, warns, res = _sim(False, scen_rows(mod31=1, r51=1, r52=17))
    assert warns == [], warns
    assert res["pass4"]["total_cap"] == 18, res["pass4"]
    assert res["pass4"]["total_need"] == 18, res["pass4"]
    assert res["pass4"]["overflow"] == 0, res["pass4"]


def t_p0_mixed_overflow():
    """P0-1: 1 + 18 при ёмкости 18 → переполнение ровно 1, одно предупреждение."""
    _insts, warns, res = _sim(False, scen_rows(mod31=1, r51=1, r52=18))
    assert res["pass4"]["overflow"] == 1, res["pass4"]
    assert len(warns) == 1 and "Превышение" in warns[0], warns


def t_p0_cap_ai():
    """P0-1: строка 51 = 20 при capAI 16 → потолок 16, остаются 2 AO, нет дубля."""
    _insts, warns, res = _sim(False, scen_rows(mod31=1, r51=20, r52=2))
    # проход 2: 16 из 20, превышение 4 — единственное предупреждение
    assert len(warns) == 1 and "Превышение" in warns[0], warns
    assert res["pass2"]["overflow"] == 4, res["pass2"]
    # проход 4: oldAI ограничен 16, +2 барьера строки 52 → ровно 18/18
    assert res["pass4"]["overflow"] == 0, res["pass4"]
    assert sum(res["pass4"]["used"]) == 18, res["pass4"]


def t_p0_mux_excluded():
    """P0-1: мультиплексор не попадает в oldAI — 18/18 без переполнения."""
    _insts, warns, res = _sim(False, scen_rows(mod31=1, mux=1, r52=18))
    assert warns == [], warns
    assert res["pass4"]["overflow"] == 0, res["pass4"]
    assert all(x.owner > 0 for x in _insts if x.is_mux), _insts


def t_pure_ao_fits():
    """Чистый AO (AIO.1.00/2, 0 AI): мультиплексор + 2 барьера — влезает."""
    _insts, warns, res = _sim(False, scen_rows(mod32=1, mux=1, r52=2))
    assert warns == [], warns
    assert res["pass4"]["total_cap"] == 2, res["pass4"]
    assert res["pass4"]["overflow"] == 0, res["pass4"]
    assert all(x.owner > 0 for x in _insts if x.is_mux), _insts


def t_pure_ao_overflow():
    """Чистый AO: мультиплексор + 3 барьера при ёмкости 2 → переполнение 1."""
    _insts, warns, res = _sim(False, scen_rows(mod32=1, mux=1, r52=3))
    assert res["pass4"]["overflow"] == 1, res["pass4"]
    assert len(warns) == 1, warns


def t_orphan_mux():
    """Сирота: D47=2 без AIO.1/AIO.3 → одно предупреждение, без падения."""
    insts, warns, res = _sim(False, scen_rows(mux=2))
    assert len(warns) == 1 and "строка 47, 2 шт." in warns[0], warns
    assert "AIO.1/AIO.3" in warns[0], warns
    assert all(x.owner == 0 for x in insts if x.is_mux), insts
    assert res["pass4"] is None


def t_mux_excludes_other_families():
    """AIO.2 не владеет мультиплексором: съёмка остаётся одиночной."""
    insts, warns, _res = _sim(False, scen_rows(mod29=1, mux=2))
    assert len(warns) == 1 and "AIO.1/AIO.3" in warns[0], warns
    assert all(x.owner == 0 for x in insts if x.is_mux), insts


def t_mux_allows_only_aio1_and_aio3():
    """AIO.1/AIO.3 допустимы, даже если AIO.3 лежит в строке семейства TC."""
    insts, warns, _res = _sim(
        False, scen_rows(mod28=1, mod29=1, mod31=1, mux=3))
    by_idx = {x.idx: x for x in insts}
    muxes = [x for x in insts if x.is_mux]
    owners = [x.owner for x in muxes]
    eligible = [x.idx for x in insts if is_mux_owner(x)]
    assert warns == [], warns
    assert len(eligible) == 2, eligible
    assert by_idx[eligible[0]].fam == FAM_TC, by_idx[eligible[0]]
    assert set(owners) == set(eligible), owners
    assert all(is_mux_owner(by_idx[o]) for o in owners), owners
    assert not any("AIO.2." in by_idx[o].name for o in owners), owners


def t_d13_yes_colocation():
    """D13=YES: мультиплексор привязан к модулю, не sep; барьеры 52 — в «S»."""
    insts, warns, res = _sim(True, scen_rows(mod31=2, mux=2, r52=1))
    assert res["pass4"] is None, res          # проходы 1/2/4 при D13=YES нет
    mods = [x for x in insts if not x.is_bar and not x.is_mux]
    muxes = [x for x in insts if x.is_mux]
    bars = [x for x in insts if x.is_bar]
    assert all(not m.is_sep for m in mods), mods
    assert all(not m.is_sep for m in muxes), muxes
    assert all(m.owner > 0 for m in muxes), muxes
    assert all(b.is_sep and b.owner == 0 for b in bars), bars
    assert warns == [], warns


def t_mux_balance():
    """Баланс 4 съёмок по 26 допустимым модулям; AIO.2 исключён."""
    insts, warns, _res = _sim(False, scen_rows(mod29=1, mod31=4, mod32=22,
                                               mux=4))
    assert warns == [], warns
    muxes = [x for x in insts if x.is_mux]
    owners = [x.owner for x in muxes]
    assert len(set(owners)) == 4, owners
    mods = [x.idx for x in insts
            if not x.is_bar and not x.is_mux and is_mux_owner(x)]
    assert owners == mods[:4], (owners, mods[:4])


def t_row48_ignored():
    """Строка 48 в старых книгах: данные есть — экземпляров нет, расчёт идёт."""
    insts, warns, res = _sim(False, scen_rows(mod31=1, row48=4, r52=2))
    assert not [x for x in insts if x.row == 48], insts
    assert warns == [], warns
    assert res["pass4"]["overflow"] == 0, res["pass4"]


def t_golden(book):
    """Золотой пример Example.xlsm: 118 каналов пула, потребность 55, 0 предупреждений."""
    g = SPEC["golden"]
    d13, rows, service = read_workbook(book)
    insts, warns, res = run_simulation(d13, rows, service,
                                       _fallback_from_bas())
    by_idx = {x.idx: x for x in insts}
    assert d13 is False, d13
    assert not [x for x in insts if x.row == 48], insts
    muxes = [x for x in insts if x.row == 47]
    assert len(muxes) == g["mux_qty"], len(muxes)
    owners = [x.owner for x in muxes]
    assert all(o > 0 for o in owners), owners
    assert all(is_mux_owner(by_idx[o]) for o in owners), owners
    assert max(Counter(owners).values()) == 1, owners
    res4 = res["pass4"]
    assert res4["total_cap"] == g["pool_channels"], res4
    assert res4["total_need"] == g["demand_channels"], res4
    assert res4["overflow"] == g["overflow"], res4
    assert warns == [], warns


TESTS = [
    ("симуляция P0-1: 1+17 влезает в 18/18", t_p0_mixed_fits),
    ("симуляция P0-1: 1+18 → переполнение 1", t_p0_mixed_overflow),
    ("симуляция P0-1: строка 51=20 → потолок AI 16, остаются 2 AO, без дубля",
     t_p0_cap_ai),
    ("симуляция P0-1: мультиплексор исключён из oldAI", t_p0_mux_excluded),
    ("симуляция: чистый AO — мультиплексор + 2 влезает", t_pure_ao_fits),
    ("симуляция: чистый AO — +3 → переполнение 1", t_pure_ao_overflow),
    ("симуляция: сирота-мультиплексор → предупреждение, без падения",
     t_orphan_mux),
    ("симуляция: AIO.2 не принимает Hart-мультиплексор",
     t_mux_excludes_other_families),
    ("симуляция: Hart-мультиплексоры только с AIO.1/AIO.3",
     t_mux_allows_only_aio1_and_aio3),
    ("симуляция: D13=YES — съёмка в шкафу «M» с модулем", t_d13_yes_colocation),
    ("симуляция: балансировка 4 съёмок по 26 допустимым модулям",
     t_mux_balance),
    ("симуляция: строка 48 игнорируется (старая книга)", t_row48_ignored),
]


def cmd_test(book):
    fails = 0
    print("== domain-spec --test: симуляция проходов 1–4 (чистый Python) ==")
    for name, fn in TESTS:
        try:
            fn()
            print("ok   " + name)
        except AssertionError as exc:
            print("FAIL " + name)
            print("       %s" % (exc,))
            fails += 1
        except Exception as exc:                     # noqa: BLE001
            print("FAIL %s — исключение: %r" % (name, exc))
            fails += 1
    if not Path(book).is_file():
        print("FAIL золотой пример: %s не найден" % Path(book).name)
        fails += 1
    else:
        try:
            t_golden(book)
            print("ok   золотой пример Example.xlsm: 118/55, 0 предупреждений")
        except AssertionError as exc:
            print("FAIL золотой пример Example.xlsm")
            print("       %s" % (exc,))
            fails += 1
        except Exception as exc:                     # noqa: BLE001
            print("FAIL золотой пример — исключение: %r" % (exc,))
            fails += 1
    print("\nтестов: %d, провалено: %d" % (len(TESTS) + 1, fails))
    if fails:
        print("FAIL domain-spec --test")
        return 1
    print("domain-spec --test: симуляция сходится")
    return 0


def cmd_dump(fmt):
    text = bas_text() if BAS.is_file() else ""
    derived = {
        "defRows": bas_array("defRows"),
        "defLensFallback": bas_array("defLensFallback"),
        "ROWS_MUX": bas_string_const("ROWS_MUX"),
        "ROWS_SEPARATE": bas_string_const("ROWS_SEPARATE"),
        "RAIL_CLASS_CLU22": bas_string_const("RAIL_CLASS_CLU22"),
        "CLU22_RAIL_PENALTY": bas_const("CLU22_RAIL_PENALTY"),
        "error_codes": sorted({int(n)
                               for n in re.findall(r"vbObjectError \+ (\d+)",
                                                   text)}),
    }
    doc = {"spec": SPEC, "module1_bas": derived}
    if fmt == "json":
        print(json.dumps(doc, ensure_ascii=False, indent=2))
        return 0

    out = ["# Доменная спецификация (domain-spec)", "",
           "| Строка | Что |", "|---|---|"]
    for r in SPEC["rows_order"]:
        row = SPEC["rows"][r]
        out.append("| %d | %s |" % (r, row.get("desc", row.get("kind"))))
    row48 = SPEC["rows"][48]
    out.append("| 48 | **удалена**: %s |" % row48["desc"])
    out += ["", "## Ёмкости модулей", "",
            "| Наименование | AI | AO |", "|---|---|---|"]
    for nm, cap in SPEC["module_capacities"].items():
        out.append("| %s | %d | %d |" % (nm, cap["AI"], cap["AO"]))
    out += ["", "## Реестр намеренного поведения", ""]
    for name, reg in SPEC["registry"].items():
        out.append("* **%s** (%s): %s" % (name, reg["status"], reg["desc"]))
    out += ["", "## Золотой пример (%s)" % SPEC["golden"]["book"], ""]
    g = SPEC["golden"]
    out.append("пул %d кан., потребность %d (5+50+0), переполнений %d, "
               "предупреждений %d"
               % (g["pool_channels"], g["demand_channels"], g["overflow"],
                  g["warnings"]))
    print("\n".join(out))
    return 0


def main(argv):
    ap = argparse.ArgumentParser(
        prog="domain-spec.py",
        description="Единая доменная спецификация: модель строк, зеркала "
                    "и обещания README (см. докстринг).")
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--check", "--validate", action="store_true",
                      help="проверить модель и зеркала (режим по умолчанию; "
                           "--validate — псевдоним)")
    mode.add_argument("--sync", action="store_true",
                      help="идемпотентно синхронизировать помеченные блоки "
                           "README и книгу с Module1.bas, затем --check")
    mode.add_argument("--test", action="store_true",
                      help="симуляция проходов 1–4 на чистом Python")
    mode.add_argument("--dump-spec", action="store_true",
                      help="напечатать каноническую модель SPEC")
    ap.add_argument("--format", choices=("json", "md"), default="json",
                    help="формат --dump-spec (по умолчанию json)")
    ap.add_argument("--book", default=str(EXAMPLE),
                    help="путь к книге примера (по умолчанию Example.xlsm)")
    args = ap.parse_args(argv[1:])

    if args.sync:
        return cmd_sync(args.book)
    if args.test:
        return cmd_test(args.book)
    if args.dump_spec:
        return cmd_dump(args.format)
    return cmd_check(args.book)


if __name__ == "__main__":
    # Вывод всегда в UTF-8: на Windows в pipe/файл (Git Bash, «> log», CI)
    # Python иначе пишет в ANSI-кодировке (cp1251/cp1252) и падает на «↔»,
    # «−», «—», а в cp1252 и на кириллице (UnicodeEncodeError). Сверяет
    # tools/domain-spec.py запуском с PYTHONIOENCODING=cp1252.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv))
