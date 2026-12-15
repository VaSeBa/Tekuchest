# -*- coding: utf-8 -*-
"""Ядро: чтение выгрузок «ССЧ» и «Причины», агрегация по справочнику, запись в отчёт текучести."""
import re
import fnmatch
import datetime as dt
from collections import defaultdict

import openpyxl
import zup_reasons
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import column_index_from_string, get_column_letter

MONTHS = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
          "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]

class AppError(Exception):
    """Ошибка, понятная пользователю."""

def norm(s):
    if s is None:
        return ""
    s = str(s).replace("\n", " ").replace("\xa0", " ").replace("ё", "е").replace("Ё", "Е")
    s = s.replace("«", '"').replace("»", '"').replace("“", '"').replace("”", '"')
    return re.sub(r"\s+", " ", s).strip().upper()

def to_num(v):
    if v is None or v == "" or v == "-":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        try:
            return float(str(v).replace(",", ".").replace(" ", ""))
        except ValueError:
            return 0.0

def parse_period(text):
    """'Август 2026' -> (8, 2026)."""
    t = str(text or "").lower()
    year = re.search(r"(20\d\d)", t)
    stems = ["январ", "феврал", "март", "апрел", "ма[йя]", "июн", "июл",
             "август", "сентябр", "октябр", "ноябр", "декабр"]
    month = None
    for i, st in enumerate(stems):
        if re.search(r"(^|\s)" + st, t):
            month = i + 1
            break
    if month and year:
        return month, int(year.group(1))
    return None

# ---------------------------------------------------------------- ССЧ
def read_ssch(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    period = None
    hdr_row = col_ssch = col_uv = None
    for r in range(1, 30):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is None:
                continue
            nv = norm(v)
            if nv.startswith("ПЕРИОД ОТЧЕТА"):
                for c2 in range(c + 1, ws.max_column + 1):
                    if ws.cell(r, c2).value:
                        period = parse_period(ws.cell(r, c2).value)
                        break
            if "СРЕДНЯЯ ЧИСЛЕНН" in nv:
                hdr_row, col_ssch = r, c
            if nv == "УВОЛЕНО":
                col_uv = c
    if not col_ssch or not col_uv:
        raise AppError("В файле ССЧ не найдены столбцы «Средняя численн.» и «Уволено».")

    levels = [ws.row_dimensions[r].outline_level for r in range(hdr_row + 1, ws.max_row + 1)]
    use_outline = 1 in levels and 2 in levels

    ops = {}       # norm(op) -> dict(name, ssch, uv)
    depts = []     # dict(op, op_key, name, ssch, uv, row)
    cur = None
    for r in range(hdr_row + 1, ws.max_row + 1):
        name = ws.cell(r, 1).value
        if name is None or str(name).strip() == "":
            continue
        name = str(name).strip()
        if use_outline:
            is_op = ws.row_dimensions[r].outline_level == 1
        else:
            is_op = (ws.cell(r, 1).alignment.indent or 0) == 0 and norm(name) != "ИТОГО"
        ssch = to_num(ws.cell(r, col_ssch).value)
        uv = to_num(ws.cell(r, col_uv).value)
        if is_op:
            cur = name
            ops[norm(name)] = {"name": name, "ssch": ssch, "uv": uv}
            continue
        if cur is None or norm(name) == "ИТОГО":
            continue
        depts.append({"op": cur, "op_key": norm(cur), "name": name, "ssch": ssch, "uv": uv, "row": r})
    if not ops:
        raise AppError("В файле ССЧ не найдено ни одного ОП (строки верхнего уровня).")
    return period, ops, depts

# ---------------------------------------------------------------- Причины
def _find_header(ws, required, max_rows=15):
    for r in range(1, max_rows + 1):
        vals = {}
        for c in range(1, min(ws.max_column, 60) + 1):
            v = ws.cell(r, c).value
            if v is not None and norm(v) not in vals:
                vals[norm(v)] = c
        if all(norm(x) in vals for x in required):
            return r, vals
    return None, None

def read_prichiny(path):
    """Прямое чтение «п»; Power Query и внешняя книга «Причины» не нужны."""
    try:
        rows, _ = zup_reasons.read_zup(path)
    except ValueError as exc:
        raise AppError(str(exc)) from exc
    return rows, zup_reasons.REASON_STATUS


# ---------------------------------------------------------------- Справочник
RULES_SHEET = "Правила"

def read_rules(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    if RULES_SHEET not in wb.sheetnames:
        raise AppError(f"В справочнике нет листа «{RULES_SHEET}».")
    ws = wb[RULES_SHEET]
    rules = []
    for r in range(2, ws.max_row + 1):
        letter = ws.cell(r, 1).value
        op = ws.cell(r, 3).value
        if not letter or not op:
            continue
        letter = str(letter).strip().upper()
        try:
            column_index_from_string(letter)
        except ValueError:
            raise AppError(f"Справочник, строка {r}: «{letter}» — не буква столбца Excel.")
        rules.append({"letter": letter, "header": str(ws.cell(r, 2).value or "").strip(),
                      "op": norm(op), "mask": norm(ws.cell(r, 4).value), "row": r})
    if not rules:
        raise AppError("Справочник пуст.")
    return rules

def match_dept(mask, name):
    if not mask:
        return True
    return fnmatch.fnmatchcase(norm(name), mask.replace("[", "[[]"))

# ---------------------------------------------------------------- Расчёт
def calculate(ssch_path, prich_path, rules_path, month, year, source="ССЧ", threshold=0.15):
    warn, log = [], []
    period, ops, depts = read_ssch(ssch_path)
    if period and period != (month, year):
        warn.append(f"Период в файле ССЧ — {MONTHS[period[0]-1]} {period[1]}, "
                    f"а выбран {MONTHS[month-1]} {year}.")
    try:
        prich_all, diagnostics = zup_reasons.read_zup(prich_path)
    except ValueError as exc:
        raise AppError(str(exc)) from exc
    reason_ref = zup_reasons.REASON_STATUS
    if diagnostics["duplicates"]:
        log.append(f"Удалено полных дублей в «п»: {diagnostics['duplicates']}.")
    if diagnostics["bad_dates"]:
        warn.append("Не распознана дата увольнения в строках «п»: " + ", ".join(map(str, diagnostics["bad_dates"])))
    rules = read_rules(rules_path)
    if not any(rl["op"] in ops for rl in rules):
        raise AppError("Структура ССЧ не соответствует справочнику: не распознано ни одного ОП. Запись отчёта заблокирована, чтобы не заменить численность прочерками. Проверьте группировку ОП → подразделение в выгрузке ССЧ.")

    prich = [p for p in prich_all if p["date"] and p["date"].month == month and p["date"].year == year]
    other = len(prich_all) - len(prich)
    if other:
        found = sorted({(p["date"].year, p["date"].month) for p in prich_all if p["date"]})
        warn.append(f"В «Причинах» {other} строк не за {MONTHS[month-1]} {year} — исключены. "
                    "Месяцы в файле: " + ", ".join(f"{MONTHS[m-1]} {y}" for y, m in found))
    if not prich:
        warn.append("В «Причинах» нет ни одного увольнения за выбранный месяц — "
                    "«уволено чисто» будет 0. Проверьте файл!")

    unknown_status = []
    for p in prich:
        st = p["status"]
        if not st:
            unknown_status.append(p)
        p["clean"] = norm(st) == "ВХОДИТ"

    agg, headers = {}, {}
    for rl in rules:
        headers.setdefault(rl["letter"], rl["header"])
        agg.setdefault(rl["letter"], {"ssch": 0.0, "uv_ssch": 0.0, "uv_pr": 0, "clean": 0,
                                      "found": False, "_d": set(), "_op": set(), "_p": set()})
    used_dept, used_pr = set(), set()
    for rl in rules:
        a = agg[rl["letter"]]
        if not rl["mask"]:
            op = ops.get(rl["op"])
            if op and rl["op"] not in a["_op"]:
                a["_op"].add(rl["op"])
                a["ssch"] += op["ssch"]
                a["uv_ssch"] += op["uv"]
                a["found"] = True
            for d in depts:
                if d["op_key"] == rl["op"]:
                    used_dept.add(d["row"])
        else:
            for d in depts:
                if d["op_key"] == rl["op"] and match_dept(rl["mask"], d["name"]):
                    used_dept.add(d["row"])
                    a["found"] = True
                    if d["row"] not in a["_d"]:
                        a["_d"].add(d["row"])
                        a["ssch"] += d["ssch"]
                        a["uv_ssch"] += d["uv"]
        for p in prich:
            if norm(p["op"]) == rl["op"] and match_dept(rl["mask"], p["dept"]):
                used_pr.add(p["row"])
                if p["row"] not in a["_p"]:
                    a["_p"].add(p["row"])
                    a["uv_pr"] += 1
                    a["clean"] += 1 if p["clean"] else 0

    results = []
    for letter in sorted(agg, key=column_index_from_string):
        a = agg[letter]
        total = a["uv_ssch"] if source == "ССЧ" else a["uv_pr"]
        ssch = round(a["ssch"], 2)
        res = {"letter": letter, "header": headers[letter], "ssch": ssch, "total": total,
               "clean": a["clean"], "uv_ssch": a["uv_ssch"], "uv_pr": a["uv_pr"],
               "found": a["found"] or a["uv_pr"] > 0, "dash": ssch <= 0,
               "rate_total": total / ssch if ssch > 0 else None,
               "rate_clean": a["clean"] / ssch if ssch > 0 else None}
        results.append(res)
        h = headers[letter] or letter
        if not res["found"]:
            continue
        if ssch <= 0 and total > 0:
            warn.append(f"{letter} «{h}»: ССЧ = 0, а уволено {total:g}.")
        if 0 < ssch < 1:
            warn.append(f"{letter} «{h}»: ССЧ {ssch} < 1 — процент текучести не показателен.")
        if res["clean"] > total:
            warn.append(f"{letter} «{h}»: «уволено чисто» ({res['clean']}) больше «уволено всего» ({total:g}).")
        if res["rate_total"] is not None and res["rate_total"] > threshold:
            warn.append(f"{letter} «{h}»: текучесть всего {res['rate_total']:.1%} — выше порога {threshold:.0%}.")
        if a["uv_ssch"] != a["uv_pr"]:
            warn.append(f"{letter} «{h}»: уволено по ССЧ {a['uv_ssch']:g}, по «Причинам» {a['uv_pr']}.")

    not_in_report = [d for d in depts if d["row"] not in used_dept and (d["ssch"] or d["uv"])]
    pr_not_in_report = [p for p in prich if p["row"] not in used_pr]

    pr_by_op = defaultdict(lambda: [0, 0])
    for p in prich:
        pr_by_op[norm(p["op"])][0] += 1
        pr_by_op[norm(p["op"])][1] += 1 if p["clean"] else 0
    op_check = []
    for k in sorted(set(ops) | set(pr_by_op)):
        o = ops.get(k, {"name": k, "ssch": 0, "uv": 0})
        op_check.append({"op": o["name"], "ssch": o["ssch"], "uv_ssch": o["uv"],
                         "uv_pr": pr_by_op[k][0], "clean": pr_by_op[k][1]})
        if k not in ops:
            warn.append(f"ОП «{k}» есть в «Причинах», но нет в ССЧ.")
    for k in sorted({rl["op"] for rl in rules}):
        if k not in ops:
            log.append(f"ОП «{k}» из справочника отсутствует в ССЧ — по его столбцам будет «-».")
    for p in unknown_status:
        warn.append(f"Нет статуса (и причины нет в справочнике причин): {p['fio']}, «{p['reason'] or 'без причины'}» "
                    "— не включён в «чисто».")

    return {"results": results, "warn": warn, "log": log, "not_in_report": not_in_report,
            "pr_not_in_report": pr_not_in_report, "op_check": op_check, "period": period,
            "month": month, "year": year, "source": source, "n_prich": len(prich),
            "n_unmapped_pr": len(pr_not_in_report), "unknown_status": unknown_status}

# ---------------------------------------------------------------- Запись в отчёт
LABELS = [("ССЧ", "ССЧ"), ("ВСЕГО_УВ", "УВОЛЕНО ВСЕГО"), ("ЧИСТО_УВ", "УВОЛЕНО ЧИСТО"),
          ("ВСЕГО_%", "ТЕКУЧЕСТЬ ВСЕГО"), ("ЧИСТО_%", "ТЕКУЧЕСТЬ ЧИСТО")]
KEYS = [k for k, _ in LABELS]

def find_block(ws, month):
    mname = norm(MONTHS[month - 1])
    for r in range(1, ws.max_row + 1):
        if norm(ws.cell(r, 1).value) == mname:
            rows = {}
            for rr in range(r, r + 6):
                lab = norm(ws.cell(rr, 2).value)
                for key, pref in LABELS:
                    if lab.startswith(pref) and key not in rows:
                        rows[key] = rr
            if len(rows) == 5:
                return rows
            raise AppError(f"На листе «{ws.title}» у месяца «{MONTHS[month-1]}» не найдены все 5 строк "
                           "(ССЧ, уволено всего, уволено чисто, текучесть всего %, текучесть чисто %).")
    raise AppError(f"На листе «{ws.title}» не найден блок месяца «{MONTHS[month-1]}» в столбце A.")

def add_block(ws, month):
    """Добавляет 5 строк месяца после блока предыдущего месяца (копия оформления)."""
    if month == 1:
        raise AppError(f"На листе «{ws.title}» нет блока «Январь». Добавьте его вручную.")
    prev = find_block(ws, month - 1)          # ошибка, если нет и предыдущего
    start = max(prev.values()) + 1
    for r in range(start, start + 5):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
            raise AppError(f"Нет места для блока «{MONTHS[month-1]}»: строка {r} листа «{ws.title}» занята.")
    order = sorted(prev, key=lambda k: prev[k])
    for i, k in enumerate(order):
        src_r, dst_r = prev[k], start + i
        if ws.row_dimensions[src_r].height:
            ws.row_dimensions[dst_r].height = ws.row_dimensions[src_r].height
        for c in range(1, ws.max_column + 1):
            src, dst = ws.cell(src_r, c), ws.cell(dst_r, c)
            if src.has_style:
                dst._style = src._style
        ws.cell(dst_r, 2).value = ws.cell(src_r, 2).value
    first_prev = min(prev.values())
    for mr in list(ws.merged_cells.ranges):
        if mr.min_col == 1 and mr.max_col == 1 and mr.min_row == first_prev:
            ws.merge_cells(start_row=start, start_column=1, end_row=start + 4, end_column=1)
            break
    ws.cell(start, 1).value = MONTHS[month - 1]
    return {k: start + i for i, k in enumerate(order)}

def block_has_data(report_path, year, month, letters):
    wb = openpyxl.load_workbook(report_path)
    if str(year) not in wb.sheetnames:
        return False
    ws = wb[str(year)]
    try:
        rows = find_block(ws, month)
    except AppError:
        return False
    return any(ws[f"{L}{rows['ССЧ']}"].value not in (None, "") for L in letters)

def write_report(report_path, out_path, calc):
    wb = openpyxl.load_workbook(report_path)
    sheet = str(calc["year"])
    if sheet not in wb.sheetnames:
        raise AppError(f"В файле отчёта нет листа «{sheet}».")
    ws = wb[sheet]
    msgs = []
    try:
        rows = find_block(ws, calc["month"])
    except AppError:
        rows = add_block(ws, calc["month"])
        msgs.append(f"На листе «{sheet}» не было блока «{MONTHS[calc['month']-1]}» — добавлен по образцу предыдущего месяца.")
    prev = None
    if calc["month"] > 1:
        try:
            prev = find_block(ws, calc["month"] - 1)
        except AppError:
            prev = None

    for res in calc["results"]:
        L = res["letter"]
        hdr_actual = ws[f"{L}1"].value
        if res["header"] and norm(hdr_actual) != norm(res["header"]):
            msgs.append(f"Столбец {L}: в отчёте заголовок «{hdr_actual}», в справочнике «{res['header']}» — "
                        "проверьте справочник.")
        c = {k: ws[f"{L}{rows[k]}"] for k in KEYS}
        if not res["found"] or res["dash"]:
            c["ССЧ"].value = "-"
            if res["found"] and (res["total"] or res["clean"]):
                c["ВСЕГО_УВ"].value, c["ЧИСТО_УВ"].value = res["total"], res["clean"]
            else:
                c["ВСЕГО_УВ"].value = c["ЧИСТО_УВ"].value = "-"
            c["ВСЕГО_%"].value = c["ЧИСТО_%"].value = "-"
        else:
            c["ССЧ"].value = res["ssch"]
            c["ВСЕГО_УВ"].value = res["total"]
            c["ЧИСТО_УВ"].value = res["clean"]
            c["ВСЕГО_%"].value = f"={L}{rows['ВСЕГО_УВ']}/{L}{rows['ССЧ']}"
            c["ЧИСТО_%"].value = f"={L}{rows['ЧИСТО_УВ']}/{L}{rows['ССЧ']}"
        if prev:
            for k in KEYS:
                src = ws[f"{L}{prev[k]}"]
                if src.has_style:
                    c[k]._style = src._style
        for k in ("ВСЕГО_%", "ЧИСТО_%"):
            if "%" not in (c[k].number_format or ""):
                c[k].number_format = "0.00%"
    wb.save(out_path)
    return msgs

def write_protocol(path, calc, extra_msgs):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDEBF7")

    def sheet(title, header, rows, widths):
        ws = wb.create_sheet(title)
        ws.append(header)
        for cell in ws[1]:
            cell.font, cell.fill = bold, fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        for r in rows:
            ws.append(r)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "A2"
        return ws

    ws = sheet("Итоги", ["Столбец", "Подразделение отчёта", "ССЧ", "Уволено всего", "Уволено чисто",
                         "Текучесть всего", "Текучесть чисто", "Уволено (ССЧ)", "Уволено (Причины)"],
               [[r["letter"], r["header"], "-" if r["dash"] else r["ssch"], r["total"], r["clean"],
                 r["rate_total"], r["rate_clean"], r["uv_ssch"], r["uv_pr"]] for r in calc["results"]],
               [9, 42, 10, 13, 13, 13, 13, 13, 15])
    for row in ws.iter_rows(min_row=2, min_col=6, max_col=7):
        for cell in row:
            cell.number_format = "0.0%"
    msgs = list(extra_msgs) + calc["warn"] + calc["log"]
    sheet("Предупреждения", ["№", "Сообщение"], [[i + 1, m] for i, m in enumerate(msgs)], [5, 150])
    sheet("Сверка по ОП", ["ОП", "ССЧ ОП", "Уволено (ССЧ)", "Уволено (Причины)", "Чисто (Причины)", "Разница ССЧ−Причины"],
          [[o["op"], o["ssch"], o["uv_ssch"], o["uv_pr"], o["clean"], o["uv_ssch"] - o["uv_pr"]]
           for o in calc["op_check"]], [45, 12, 14, 17, 16, 20])
    sheet("ССЧ не вошло в отчёт", ["ОП", "Подразделение", "ССЧ", "Уволено"],
          [[d["op"], d["name"], d["ssch"], d["uv"]] for d in calc["not_in_report"]], [42, 75, 10, 10])
    sheet("Причины не вошли", ["ФИО", "ОП", "Подразделение (группа)", "Статус", "Причина"],
          [[p["fio"], p["op"], p["dept"], p["status"], p["reason"]] for p in calc["pr_not_in_report"]],
          [35, 35, 55, 12, 70])
    sheet("Причины на уточнение", ["Строка п", "Табельный номер", "ФИО", "ОП", "Подразделение", "Причина"],
          [[p["row"], p.get("tab", ""), p["fio"], p["op"], p["dept"], p["reason"] or "(пусто)"]
           for p in calc.get("unknown_status", [])], [12, 18, 35, 35, 55, 70])
    wb.save(path)

