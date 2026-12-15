# -*- coding: utf-8 -*-
"""Текучесть по подразделениям — сборка из выгрузок «ССЧ» и «Причины»."""
import os
import sys
import json
import shutil
import threading
import traceback
import datetime as dt
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import core
import zup_reasons
import rules_default

APP_TITLE = "Текучесть по подразделениям v1.1"

def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))

SETTINGS = os.path.join(app_dir(), "текучесть_настройки.json")
DEFAULT_RULES = os.path.join(app_dir(), "Справочник_столбцов.xlsx")


def bundled_rules_path():
    return os.path.join(getattr(sys, "_MEIPASS", app_dir()), "Справочник_столбцов.xlsx")


def ensure_default_rules():
    if os.path.isfile(DEFAULT_RULES):
        return
    bundled = bundled_rules_path()
    if os.path.isfile(bundled):
        shutil.copy2(bundled, DEFAULT_RULES)
    else:
        rules_default.create_rules_file(DEFAULT_RULES)

def load_settings():
    try:
        with open(SETTINGS, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def save_settings(d):
    try:
        with open(SETTINGS, "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=1)
    except Exception:
        pass

def open_path(p):
    try:
        os.startfile(p)  # Windows
    except AttributeError:
        import subprocess
        subprocess.Popen(["xdg-open", p])

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("900x640")
        self.minsize(760, 520)
        s = load_settings()
        self.v_ssch = tk.StringVar(value=s.get("ssch", ""))
        self.v_prich = tk.StringVar(value=s.get("zup", ""))
        self.v_report = tk.StringVar(value=s.get("report", ""))
        saved_rules = s.get("rules", DEFAULT_RULES)
        self.v_rules = tk.StringVar(value=saved_rules if os.path.isfile(saved_rules or "") else DEFAULT_RULES)
        self.v_month = tk.StringVar(value=s.get("month", core.MONTHS[(dt.date.today().month - 2) % 12]))
        self.v_year = tk.StringVar(value=s.get("year", str(dt.date.today().year)))
        self.v_source = tk.StringVar(value=s.get("source", "ССЧ"))
        self.v_thr = tk.StringVar(value=s.get("threshold", "15"))
        self.last_out = None
        self.last_prot = None
        self._build()
        if not os.path.exists(self.v_rules.get()) and self.v_rules.get() == DEFAULT_RULES:
            try:
                ensure_default_rules()
                self.log(f"Подготовлен справочник: {DEFAULT_RULES}")
            except Exception as e:
                self.log(f"Не удалось создать справочник: {e}")

    # ---------------- интерфейс
    def _build(self):
        pad = {"padx": 6, "pady": 3}
        frm = ttk.LabelFrame(self, text="Файлы")
        frm.pack(fill="x", padx=8, pady=6)
        rows = [("Выгрузка ССЧ (1С «Коэффициент текучести»):", self.v_ssch, self._pick_ssch),
                ("Выгрузка ЗУП «п» (без Power Query):", self.v_prich, None),
                ("Файл «Текучесть по подразделениям»:", self.v_report, None),
                ("Справочник столбцов:", self.v_rules, None)]
        for i, (lab, var, cb) in enumerate(rows):
            ttk.Label(frm, text=lab).grid(row=i, column=0, sticky="w", **pad)
            ttk.Entry(frm, textvariable=var).grid(row=i, column=1, sticky="ew", **pad)
            ttk.Button(frm, text="Обзор…", command=cb or (lambda v=var: self._pick(v))).grid(row=i, column=2, **pad)
        ttk.Button(frm, text="Открыть", command=lambda: self._open(self.v_rules.get())).grid(row=3, column=3, **pad)
        frm.columnconfigure(1, weight=1)

        opt = ttk.LabelFrame(self, text="Параметры")
        opt.pack(fill="x", padx=8, pady=2)
        ttk.Label(opt, text="Месяц:").grid(row=0, column=0, **pad)
        ttk.Combobox(opt, textvariable=self.v_month, values=core.MONTHS, width=11, state="readonly").grid(row=0, column=1, **pad)
        ttk.Label(opt, text="Год:").grid(row=0, column=2, **pad)
        ttk.Spinbox(opt, textvariable=self.v_year, from_=2023, to=2035, width=6).grid(row=0, column=3, **pad)
        ttk.Label(opt, text="«Уволено всего» брать из:").grid(row=0, column=4, padx=(18, 4))
        ttk.Radiobutton(opt, text="ССЧ (столбец «Уволено»)", variable=self.v_source, value="ССЧ").grid(row=0, column=5)
        ttk.Radiobutton(opt, text="«п» (кол-во строк)", variable=self.v_source, value="Причины").grid(row=0, column=6)
        ttk.Label(opt, text="Порог текучести для предупреждения, %:").grid(row=1, column=0, columnspan=3, sticky="w", **pad)
        ttk.Spinbox(opt, textvariable=self.v_thr, from_=1, to=100, width=6).grid(row=1, column=3, **pad)

        btn = ttk.Frame(self)
        btn.pack(fill="x", padx=8, pady=6)
        self.b_run = ttk.Button(btn, text="▶  Сформировать", command=self.run)
        self.b_run.pack(side="left")
        self.b_out = ttk.Button(btn, text="Открыть отчёт", command=lambda: self._open(self.last_out), state="disabled")
        self.b_out.pack(side="left", padx=6)
        self.b_prot = ttk.Button(btn, text="Открыть протокол", command=lambda: self._open(self.last_prot), state="disabled")
        self.b_prot.pack(side="left")
        ttk.Button(btn, text="Новый черновой справочник…", command=self.new_rules).pack(side="right")

        helpbar = ttk.Frame(self)
        helpbar.pack(fill="x", padx=8, pady=3)
        ttk.Button(helpbar, text="Проверить файл «п»", command=self.preview_zup).pack(side="left")
        ttk.Button(helpbar, text="Инструкция", command=self.show_help).pack(side="left", padx=6)
        ttk.Button(helpbar, text="Справочник причин (70)", command=self.show_reasons).pack(side="left")
        lf = ttk.LabelFrame(self, text="Журнал")
        lf.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.txt = tk.Text(lf, wrap="word", font=("Consolas", 9))
        sb = ttk.Scrollbar(lf, command=self.txt.yview)
        self.txt.configure(yscrollcommand=sb.set)
        self.txt.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.txt.tag_config("warn", foreground="#B45F06")
        self.txt.tag_config("err", foreground="#C00000")
        self.txt.tag_config("ok", foreground="#2E7D32")

    def show_help(self):
        messagebox.showinfo(APP_TITLE,
            "1. Выберите выгрузку ССЧ (Коэффициент текучести).\\n"
            "2. Выберите исходную выгрузку ЗУП «п.xlsx».\\n"
            "3. Выберите итоговый отчёт и справочник столбцов. Закройте отчёт в Excel.\\n"
            "4. Проверьте месяц и год, нажмите «Проверить файл «п»».\\n"
            "5. Проверьте неизвестные причины, затем нажмите «Сформировать».\\n\\n"
            "Обработка выполняется внутри программы: фильтр по должности, "
            "нормализация HR-причины, удаление полных дублей, "
            "сопоставление с 70 причинами. «Входит» — чистая текучесть; "
            "«Не входит» — исключается из чистой. Неизвестные причины выводятся отдельно. "
            "Внешний файл «Причины» и обновление Power Query больше не нужны. "
            "Перед записью отчёта создаётся резервная копия.")

    def show_reasons(self):
        win = tk.Toplevel(self)
        win.title("Встроенный справочник причин")
        win.geometry("850x500")
        tree = ttk.Treeview(win, columns=("reason","status"), show="headings")
        tree.heading("reason", text="Причина по мнению HR")
        tree.heading("status", text="Статус")
        tree.column("reason", width=690)
        tree.column("status", width=100)
        bar = ttk.Scrollbar(win, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        tree.pack(fill="both", expand=True)
        for reason, status in sorted(zup_reasons.REASON_STATUS.items()):
            tree.insert("", "end", values=(reason, status))

    def preview_zup(self):
        try:
            month = core.MONTHS.index(self.v_month.get()) + 1
            year = int(self.v_year.get())
            rows, diag = zup_reasons.read_zup(self.v_prich.get())
            selected, counts = zup_reasons.summary(rows, month, year)
            self.txt.delete("1.0", "end")
            self.log(f"Проверка «п»: {core.MONTHS[month-1]} {year}")
            self.log(f"Всего за месяц: {len(selected)}; входит: {counts['Входит']}; "
                     f"не входит: {counts['Не входит']}; требует уточнения: {counts['Требует уточнения']}.", "ok")
            self.log(f"Удалено полных дублей: {diag['duplicates']}; строк вне периода: {len(rows)-len(selected)}.")
            if diag["bad_dates"]:
                self.log("Неверные даты увольнения: строки " + ", ".join(map(str, diag["bad_dates"])), "warn")
            for p in selected:
                if not p["status"]:
                    self.log(f"Строка {p['row']} | {p['fio']} | {p['op']} | {p['reason'] or '(пусто)'}", "warn")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))

    def log(self, msg, tag=None):
        self.txt.insert("end", msg + "\n", tag)
        self.txt.see("end")
        self.update_idletasks()

    def _pick(self, var):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")],
                                       initialdir=os.path.dirname(var.get()) if var.get() else None)
        if p:
            var.set(p)

    def _pick_ssch(self):
        self._pick(self.v_ssch)
        p = self.v_ssch.get()
        if p and os.path.exists(p):
            try:
                period, _, _ = core.read_ssch(p)
                if period:
                    self.v_month.set(core.MONTHS[period[0] - 1])
                    self.v_year.set(str(period[1]))
                    self.log(f"Период в ССЧ: {core.MONTHS[period[0]-1]} {period[1]} — подставлен.")
            except Exception as e:
                self.log(f"Не удалось прочитать период из ССЧ: {e}", "warn")

    def _open(self, p):
        if p and os.path.exists(p):
            open_path(p)
        else:
            messagebox.showwarning(APP_TITLE, "Файл не найден.")

    def new_rules(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Справочник_столбцов.xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if p:
            rules_default.create_rules_file(p)
            self.v_rules.set(p)
            self.log(f"Создан черновой справочник: {p}", "ok")

    # ---------------- запуск
    def run(self):
        paths = {"ССЧ": self.v_ssch.get(), "Причины": self.v_prich.get(),
                 "Текучесть": self.v_report.get(), "Справочник": self.v_rules.get()}
        for k, p in paths.items():
            if not p or not os.path.exists(p):
                messagebox.showerror(APP_TITLE, f"Не выбран или не найден файл: {k}")
                return
        try:
            month = core.MONTHS.index(self.v_month.get()) + 1
            year = int(self.v_year.get())
            thr = float(str(self.v_thr.get()).replace(",", ".")) / 100
        except ValueError:
            messagebox.showerror(APP_TITLE, "Проверьте месяц, год и порог.")
            return
        save_settings({"ssch": paths["ССЧ"], "zup": paths["Причины"], "report": paths["Текучесть"],
                       "rules": paths["Справочник"], "month": self.v_month.get(), "year": str(year),
                       "source": self.v_source.get(), "threshold": self.v_thr.get()})
        self.b_run.config(state="disabled")
        threading.Thread(target=self._work, args=(paths, month, year, thr), daemon=True).start()

    def _work(self, paths, month, year, thr):
        try:
            self.after(0, self.txt.delete, "1.0", "end")
            self._log_s(f"=== {core.MONTHS[month-1]} {year} | «уволено всего» из: {self.v_source.get()} ===")
            self._log_s("Читаю файлы…")
            calc = core.calculate(paths["ССЧ"], paths["Причины"], paths["Справочник"], month, year,
                                  source=self.v_source.get(), threshold=thr)
            self._log_s(f"Увольнений в «п» за месяц: {calc['n_prich']}, "
                        f"из них не попали ни в один столбец: {calc['n_unmapped_pr']}.")

            letters = [r["letter"] for r in calc["results"]]
            if core.block_has_data(paths["Текучесть"], year, month, letters):
                ok = self._ask(f"В отчёте уже есть данные за {core.MONTHS[month-1]} {year}. Перезаписать?")
                if not ok:
                    self._log_s("Отменено пользователем.", "warn")
                    return

            src = paths["Текучесть"]
            folder = os.path.dirname(src)
            stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            bdir = os.path.join(folder, "_резервные_копии")
            os.makedirs(bdir, exist_ok=True)
            backup = os.path.join(bdir, f"{os.path.splitext(os.path.basename(src))[0]}_{stamp}.xlsx")
            shutil.copy2(src, backup)
            self._log_s(f"Резервная копия: {backup}")

            out = src
            try:
                msgs = core.write_report(src, out, calc)
            except PermissionError:
                raise core.AppError("Файл отчёта открыт в Excel — закройте его и повторите.")
            prot = os.path.join(folder, f"Протокол_текучесть_{core.MONTHS[month-1]}_{year}_{stamp}.xlsx")
            core.write_protocol(prot, calc, msgs)
            self.last_out, self.last_prot = out, prot

            self._log_s("")
            self._log_s(f"{'Стлб':<5}{'Подразделение':<46}{'ССЧ':>9}{'Всего':>7}{'Чисто':>7}{'Тек.%':>8}")
            for r in calc["results"]:
                rate = f"{r['rate_total']*100:.1f}" if r["rate_total"] is not None else "-"
                ssch = "-" if r["dash"] else f"{r['ssch']:g}"
                self._log_s(f"{r['letter']:<5}{r['header'][:45]:<46}{ssch:>9}{r['total']:>7g}{r['clean']:>7}{rate:>8}")
            allw = msgs + calc["warn"] + calc["log"]
            if allw:
                self._log_s("")
                self._log_s(f"Предупреждения ({len(allw)}) — подробнее в протоколе:", "warn")
                for m in allw[:40]:
                    self._log_s("  • " + m, "warn")
                if len(allw) > 40:
                    self._log_s(f"  … и ещё {len(allw)-40}", "warn")
            self._log_s("")
            self._log_s(f"Готово. Отчёт обновлён: {out}", "ok")
            self._log_s(f"Протокол: {prot}", "ok")
            self.after(0, lambda: (self.b_out.config(state="normal"), self.b_prot.config(state="normal")))
        except core.AppError as e:
            self._log_s(f"ОШИБКА: {e}", "err")
            self.after(0, lambda msg=str(e): messagebox.showerror(APP_TITLE, msg))
        except Exception as e:
            tb = traceback.format_exc()
            self._log_s(f"НЕПРЕДВИДЕННАЯ ОШИБКА: {e}\n{tb}", "err")
            try:
                with open(os.path.join(app_dir(), "ошибка.log"), "w", encoding="utf-8") as f:
                    f.write(tb)
            except Exception:
                pass
            self.after(0, lambda msg=str(e): messagebox.showerror(APP_TITLE, f"Ошибка: {msg}\nПодробности в журнале."))
        finally:
            self.after(0, lambda: self.b_run.config(state="normal"))

    def _log_s(self, msg, tag=None):
        self.after(0, self.log, msg, tag)

    def _ask(self, q):
        ev = threading.Event()
        res = {}

        def ask():
            res["v"] = messagebox.askyesno(APP_TITLE, q)
            ev.set()
        self.after(0, ask)
        ev.wait()
        return res["v"]

if __name__ == "__main__":
    import warnings
    warnings.filterwarnings("ignore")
    if "--self-test" in sys.argv:
        # No employee data or GUI required for CI packaging check.
        rules = core.read_rules(bundled_rules_path())
        if len(rules) != 120 or len(zup_reasons.REASON_STATUS) != 70:
            raise SystemExit(1)
        raise SystemExit(0)
    App().mainloop()

