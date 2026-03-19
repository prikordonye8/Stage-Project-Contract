"""
DocFiller — Ukrainian Voices Refugee Committee
Заполняет Convention + Annexe из списка волонтёров (xlsx)
Запуск: python main.py
pip install openpyxl python-docx
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import os
import copy
import re
import datetime

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from docx import Document as DocxDocument
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


BG       = "#0d0d14"
BG2      = "#13131e"
BG3      = "#1a1a28"
CARD     = "#1f1f30"
ACCENT   = "#5b54e8"
ACCENT_H = "#7b74ff"
SUCCESS  = "#3ecf6e"
DANGER   = "#e05555"
WARNING  = "#f0a030"
FG       = "#e0e0f0"
FG2      = "#8888aa"
BORDER   = "#2a2a42"

FT       = ("Segoe UI", 10)
FT_B     = ("Segoe UI", 10, "bold")
FT_TITLE = ("Segoe UI", 13, "bold")
FT_S     = ("Segoe UI", 9)
FT_MONO  = ("Consolas", 9)


TEMPLATE_CONVENTION = "template_convention.docx"
TEMPLATE_ANNEXE     = "template_annexe.docx"
DEFAULT_XLSX        = "List_of_volunteers_2026.xlsx"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DocFiller — Ukrainian Voices")
        self.geometry("1150x700")
        self.minsize(920, 560)
        self.configure(bg=BG)

        self.xlsx_path = tk.StringVar(value="")
        self.volunteers: list[dict] = []
        self._all_rows: list[dict] = []

        self._setup_styles()
        self._build_ui()
        self._check_deps()

     
        if os.path.exists(DEFAULT_XLSX):
            self.xlsx_path.set(DEFAULT_XLSX)
            self._load_xlsx(DEFAULT_XLSX)


    def _setup_styles(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("TFrame",            background=BG)
        s.configure("Top.TFrame",        background=BG2)
        s.configure("TLabel",            background=BG,   foreground=FG,  font=FT)
        s.configure("Muted.TLabel",      background=BG,   foreground=FG2, font=FT_S)
        s.configure("Top.TLabel",        background=BG2,  foreground=FG,  font=FT)
        s.configure("Treeview",
            background=CARD, foreground=FG,
            fieldbackground=CARD, rowheight=26,
            borderwidth=0, font=FT_S)
        s.configure("Treeview.Heading",
            background=BG3, foreground=FG2,
            font=("Segoe UI", 9, "bold"), borderwidth=0, relief="flat")
        s.map("Treeview",
            background=[("selected", ACCENT)],
            foreground=[("selected", "#fff")])
        s.configure("TEntry",
            fieldbackground=BG3, foreground=FG,
            insertcolor=FG, borderwidth=0, relief="flat", font=FT_S)
        s.configure("TScrollbar",
            background=BG3, troughcolor=BG, borderwidth=0, arrowsize=10)


    def _build_ui(self):
        self.grid_rowconfigure(2, weight=1)
        self.grid_columnconfigure(0, weight=1)

        top = tk.Frame(self, bg=BG2)
        top.grid(row=0, column=0, sticky="ew")
        top.grid_columnconfigure(2, weight=1)

        tk.Label(top, text="⬡  DocFiller", bg=BG2, fg=ACCENT,
                 font=("Segoe UI", 13, "bold")).grid(row=0, column=0,
                 padx=20, pady=12)
        tk.Label(top, text="Ukrainian Voices Refugee Committee",
                 bg=BG2, fg=FG2, font=FT_S).grid(row=0, column=1,
                 padx=0, pady=12)

        self.dep_lbl = tk.Label(top, text="", bg=BG2, fg=WARNING, font=FT_S)
        self.dep_lbl.grid(row=0, column=2, padx=10)

       
        file_bar = tk.Frame(self, bg=BG3)
        file_bar.grid(row=1, column=0, sticky="ew", padx=0, pady=0)
        file_bar.grid_columnconfigure(1, weight=1)

        tk.Label(file_bar, text="Файл волонтёров (xlsx):",
                 bg=BG3, fg=FG2, font=FT_S).grid(row=0, column=0,
                 padx=(16, 6), pady=8)

        self.path_entry = ttk.Entry(file_bar, textvariable=self.xlsx_path,
                                    font=FT_S, state="readonly")
        self.path_entry.grid(row=0, column=1, sticky="ew", padx=4, pady=8)

        self._btn(file_bar, "📂 Открыть", self._browse_xlsx, BG3
                  ).grid(row=0, column=2, padx=(4, 6), pady=6)
        self._btn(file_bar, "↻ Обновить", lambda: self._load_xlsx(self.xlsx_path.get()), BG3
                  ).grid(row=0, column=3, padx=(0, 16), pady=6)

     
        tk.Frame(self, bg=BORDER, height=1).grid(row=2, column=0, sticky="ew")

      
        main = tk.Frame(self, bg=BG)
        main.grid(row=3, column=0, sticky="nsew", padx=18, pady=14)
        main.grid_rowconfigure(1, weight=1)
        main.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)

     
        sf = tk.Frame(main, bg=BG)
        sf.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        sf.grid_columnconfigure(1, weight=1)

        tk.Label(sf, text="🔍", bg=BG, fg=FG2, font=FT_S
                 ).grid(row=0, column=0, padx=(0, 6))
        self.search_var = tk.StringVar()
        self.search_var.trace("w", lambda *_: self._filter())
        ttk.Entry(sf, textvariable=self.search_var, font=FT_S
                  ).grid(row=0, column=1, sticky="ew")

        tk.Label(sf, text=f"  ", bg=BG).grid(row=0, column=2)
        self.count_lbl = tk.Label(sf, text="Загрузите файл",
                                  bg=BG, fg=FG2, font=FT_S)
        self.count_lbl.grid(row=0, column=3, padx=(8, 0))

      
        tf = tk.Frame(main, bg=CARD)
        tf.grid(row=1, column=0, sticky="nsew")
        tf.grid_rowconfigure(0, weight=1)
        tf.grid_columnconfigure(0, weight=1)

        cols = ("n", "fk", "department", "email", "phone", "address",
                "reg_num", "iban", "contract_date", "description")
        self.tree = ttk.Treeview(tf, columns=cols, show="headings",
                                  selectmode="browse")
        heads = {
            "n":             ("№",         38),
            "fk":            ("ФИО",       180),
            "department":    ("Отдел",     130),
            "email":         ("E-mail",    170),
            "phone":         ("Телефон",   115),
            "address":       ("Адрес",     190),
            "reg_num":       ("№ Карты A", 115),
            "iban":          ("IBAN",      165),
            "contract_date": ("Контракт",  90),
            "description":   ("Описание",  220),
        }
        for col, (text, w) in heads.items():
            self.tree.heading(col, text=text,
                              command=lambda c=col: self._sort(c))
            self.tree.column(col, width=w, minwidth=30)

        vsb = ttk.Scrollbar(tf, orient="vertical",   command=self.tree.yview)
        hsb = ttk.Scrollbar(tf, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)
        self.tree.bind("<Double-1>", lambda e: self._generate_both())

       
        gf = tk.Frame(main, bg=BG)
        gf.grid(row=2, column=0, sticky="ew", pady=(14, 0))

        tk.Label(gf, text="Выберите волонтёра и создайте документы:",
                 bg=BG, fg=FG2, font=FT_S).pack(side="left")

        btn_row = tk.Frame(gf, bg=BG)
        btn_row.pack(side="right")

        self.btn_conv = self._btn(btn_row, "📄 Convention (.docx)",
                                  self._generate_convention, ACCENT)
        self.btn_conv.pack(side="left", padx=(0, 8))

        self.btn_ann = self._btn(btn_row, "📋 Annexe (.docx)",
                                 self._generate_annexe, "#3a6fe0")
        self.btn_ann.pack(side="left", padx=(0, 8))

        self.btn_both = self._btn(btn_row, "⚡ Оба документа",
                                  self._generate_both, SUCCESS)
        self.btn_both.pack(side="left")

        
        self.status_lbl = tk.Label(self, text="",
                                   bg=BG2, fg=FG2, font=FT_S, anchor="w")
        self.status_lbl.grid(row=4, column=0, sticky="ew", padx=18, pady=4)

    
        self.info_frame = tk.Frame(self, bg=BG2)
        self.info_frame.grid(row=5, column=0, sticky="ew")
        self.info_lbl = tk.Label(self.info_frame, text="",
                                  bg=BG2, fg=ACCENT_H,
                                  font=("Segoe UI", 9, "bold"), anchor="w")
        self.info_lbl.pack(side="left", padx=18, pady=6)

   
    def _btn(self, parent, text, cmd, bg):
        return tk.Button(parent, text=text, command=cmd,
                         bg=bg, fg=FG, font=FT_S,
                         bd=0, padx=11, pady=5, cursor="hand2",
                         activebackground=ACCENT_H, activeforeground="#fff",
                         relief="flat")

   
    def _check_deps(self):
        missing = []
        if not HAS_OPENPYXL: missing.append("openpyxl")
        if not HAS_DOCX:     missing.append("python-docx")
        if missing:
            self.dep_lbl.config(
                text=f"⚠ Установите: pip install {' '.join(missing)}")


    def _browse_xlsx(self):
        path = filedialog.askopenfilename(
            title="Выберите файл волонтёров",
            filetypes=[("Excel файлы", "*.xlsx *.xls"), ("Все файлы", "*.*")])
        if path:
            self.xlsx_path.set(path)
            self._load_xlsx(path)

    def _load_xlsx(self, path):
        if not path or not os.path.exists(path):
            self._set_status(f"Файл не найден: {path}", DANGER)
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("Ошибка", "Установите openpyxl:\npip install openpyxl")
            return

        def task():
            try:
                wb = openpyxl.load_workbook(path, data_only=True)
                ws = wb.active
                rows = list(ws.iter_rows(values_only=True))
                self.after(0, lambda: self._populate(rows))
            except Exception as e:
                self.after(0, lambda: self._set_status(f"Ошибка чтения: {e}", DANGER))

        threading.Thread(target=task, daemon=True).start()
        self._set_status("Загрузка...", FG2)

    def _populate(self, rows):
        if not rows:
            return

        header = [str(h).strip() if h else "" for h in rows[0]]


        def find_col(*keywords):
            for ki, h in enumerate(header):
                hu = h.upper()
                if all(k.upper() in hu for k in keywords):
                    return ki
            return None

        idx = {
            "n":             find_col("N°") or find_col("N°") or 0,
            "fk":            find_col("FK") or 1,
            "email":         find_col("EMAIL") or 2,
            "phone":         find_col("TÉLÉPHONE") or find_col("TELEPHONE") or 3,
            "telegram":      find_col("TELEGRAM") or 4,
            "address":       find_col("ADRESSE") or 5,
            "reg_num":       find_col("ENREGISTREMENT") or find_col("CARTE") or 6,
            "iban":          find_col("BANCAIRE") or find_col("IBAN") or 7,
            "contract_date": find_col("contract") or find_col("1st") or 8,
            "department":    find_col("DEPARTMENT") or 9,
            "description":   find_col("DESCRIPTION") or 10,
            "languages":     find_col("LANG") or 11,
        }

        def g(row, key):
            i = idx.get(key)
            if i is None or i >= len(row):
                return ""
            v = row[i]
            return str(v).strip() if v is not None else ""

        volunteers = []
        for row in rows[1:]:
            if not any(row):
                continue

            fk = g(row, "fk")
            if not fk:
                continue

            
            parts = fk.strip().split()
            nom    = parts[0] if parts else ""
            prenom = " ".join(parts[1:]) if len(parts) > 1 else ""

            volunteers.append({
                "n":             g(row, "n"),
                "fk":            fk,
                "nom":           nom,
                "prenom":        prenom,
                "email":         g(row, "email"),
                "phone":         g(row, "phone"),
                "telegram":      g(row, "telegram"),
                "address":       g(row, "address"),
                "reg_num":       g(row, "reg_num"),
                "iban":          g(row, "iban"),
                "contract_date": g(row, "contract_date"),
                "department":    g(row, "department"),
                "description":   g(row, "description"),
                "languages":     g(row, "languages"),
            })

        self._all_rows = volunteers
        self.volunteers = volunteers
        self._render(volunteers)
        self._set_status(f"Загружено: {len(volunteers)} волонтёров из {self.xlsx_path.get()}", SUCCESS)

  
    def _render(self, rows):
        self.tree.delete(*self.tree.get_children())
        for i, v in enumerate(rows):
            self.tree.insert("", "end", iid=str(i), values=(
                v["n"], v["fk"], v["department"], v["email"],
                v["phone"], v["address"], v["reg_num"],
                v["iban"], v["contract_date"], v["description"]
            ))
        self.count_lbl.config(text=f"Всего: {len(rows)}")

    def _filter(self):
        q = self.search_var.get().lower()
        if not q:
            self._render(self._all_rows)
            return
        filtered = [v for v in self._all_rows
                    if any(q in str(val).lower() for val in v.values())]
        self._render(filtered)

    def _sort(self, col):
        self._all_rows.sort(key=lambda v: str(v.get(col, "")))
        self._filter()

    def _on_select(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        shown = self._get_shown_rows()
        if idx < len(shown):
            v = shown[idx]
            self.info_lbl.config(
                text=f"✔ Выбран: {v['fk']}   |   {v['department']}   |   {v['email']}")

    def _get_shown_rows(self):
        q = self.search_var.get().lower()
        if not q:
            return self._all_rows
        return [v for v in self._all_rows
                if any(q in str(val).lower() for val in v.values())]

    def _get_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Выбор", "Выберите волонтёра в таблице.")
            return None
        idx = int(sel[0])
        shown = self._get_shown_rows()
        if idx >= len(shown):
            return None
        return shown[idx]


    def _generate_convention(self):
        v = self._get_selected()
        if v:
            self._gen_doc("convention", v)

    def _generate_annexe(self):
        v = self._get_selected()
        if v:
            self._gen_doc("annexe", v)

    def _generate_both(self):
        v = self._get_selected()
        if not v:
            return
        if not HAS_DOCX:
            messagebox.showerror("Ошибка", "Установите python-docx:\npip install python-docx")
            return
        paths = []
        for doc_type in ("convention", "annexe"):
            try:
                path = generate_document(doc_type, v)
                paths.append(path)
            except Exception as e:
                messagebox.showerror("Ошибка", f"{doc_type}: {e}")
                return
        self._set_status(f"✔ Созданы документы для {v['fk']}", SUCCESS)
        if messagebox.askyesno("Готово",
                f"Оба документа созданы:\n" + "\n".join(paths) + "\n\nОткрыть папку?"):
            os.startfile(os.path.dirname(os.path.abspath(paths[0])))

    def _gen_doc(self, doc_type, v):
        if not HAS_DOCX:
            messagebox.showerror("Ошибка", "Установите python-docx:\npip install python-docx")
            return
        try:
            path = generate_document(doc_type, v)
            self._set_status(f"✔ Создан: {path}", SUCCESS)
            if messagebox.askyesno("Готово", f"Документ создан:\n{path}\n\nОткрыть?"):
                os.startfile(os.path.abspath(path))
        except Exception as e:
            messagebox.showerror("Ошибка генерации", str(e))

    def _set_status(self, text, color=None):
        self.status_lbl.config(text=text, fg=color or FG2)





def _today_fr():
    """Дата в французском формате: 19 mars 2026"""
    months = ["janvier","février","mars","avril","mai","juin",
              "juillet","août","septembre","octobre","novembre","décembre"]
    d = datetime.date.today()
    return f"{d.day} {months[d.month-1]} {d.year}"


def _set_para(para, text):
    """Записывает текст в параграф, сохраняя форматирование первого run."""
    if para.runs:
        para.runs[0].text = text
        for r in para.runs[1:]:
            r.text = ""
    else:
        para.add_run(text)


def generate_document(doc_type: str, vol: dict) -> str:
    """
    doc_type: 'convention' | 'annexe'
    vol: словарь с данными волонтёра
    Возвращает путь к созданному файлу.
    """
    from docx import Document

    if doc_type == "convention":
        tpl_name = TEMPLATE_CONVENTION
    else:
        tpl_name = TEMPLATE_ANNEXE

    if not os.path.exists(tpl_name):
        raise FileNotFoundError(
            f"Шаблон не найден: {tpl_name}\n"
            f"Положите файл рядом с main.py под именем '{tpl_name}'"
        )

    doc = Document(tpl_name)
    p   = doc.paragraphs
    today = _today_fr()

    nom    = vol.get("nom", "")
    prenom = vol.get("prenom", "")
    phone  = vol.get("phone", "")
    tg     = vol.get("telegram", "") or phone

    if doc_type == "convention":
      
        _set_para(p[25], f"Nom : {nom}")
        _set_para(p[27], f"Prénom : {prenom}")
        _set_para(p[31], f"\xa0{vol.get('address', '')}")
        _set_para(p[33], f"E-MAIL : {vol.get('email', '')}")
        _set_para(p[35], f"N° Registre National : {vol.get('reg_num', '')}")
        _set_para(p[37], f"IBAN : {vol.get('iban', '')}")
        _set_para(p[39], f"Téléphone (belge) : {phone}")
        _set_para(p[41], f"Telegram : {tg}")
        # Дата подписания
        _set_para(p[116],
            f"Ainsi fait Rue de la Loi 89, 1040 Bruxelles, le {today}.")

    else: 
        
        _set_para(p[1],  f"conclue le\xa0{today}")
        _set_para(p[10], f"Nom : {nom}")
        _set_para(p[12], f"Prénom : {prenom}")
        _set_para(p[14], f"N° Registre National : {vol.get('reg_num', '')}")
        _set_para(p[34],
            f"Ainsi fait Rue de la Loi 89, 1040 Bruxelles, le {today}.")

    safe_name = re.sub(r'[\\/*?:"<>|]', "_", vol.get("fk", "unknown"))
    fname = f"{doc_type.capitalize()}_{safe_name}.docx"
    doc.save(fname)
    return os.path.abspath(fname)



if __name__ == "__main__":

    for src, dst in [
        ("Convention_volonatriat_AS_UVCC_FINAL_Misha.docx", TEMPLATE_CONVENTION),
        ("Annexe_СС_Events_Misha.docx", TEMPLATE_ANNEXE),
    ]:
        if os.path.exists(src) and not os.path.exists(dst):
            import shutil
            shutil.copy(src, dst)

    app = App()
    app.mainloop()
