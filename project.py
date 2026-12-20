import re
import sqlite3
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import messagebox, ttk
import pandas as pd
ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
DB = ROOT / "phonebook.sqlite3"
FILES = {
    "messages": DATA / "Текстовые сообщения.xlsx",
    "phones": DATA / "Данные_ID_phone.xlsx",
    "names": DATA / "Данные_ФИО.xlsx",
}

def digits(value):
    if pd.isna(value):
        return ""
    return re.sub(r"\D", "", str(value))

def normalize_phone(value):
    phone = digits(value)
    if len(phone) == 10:
        phone = "7" + phone
    if len(phone) == 11 and phone[0] == "8":
        phone = "7" + phone[1:]
    if len(phone) == 11 and phone[0] == "7":
        return phone
    return ""

def safe_date(value):
    if pd.isna(value):
        return None
    try:
        birth_date = pd.to_datetime(
            value,
            errors="coerce",
            dayfirst=True,
        )
        if pd.isna(birth_date):
            return None
        birth_date = birth_date.date()
        if birth_date > date.today() or birth_date.year < 1900:
            return None
        return birth_date
    except (TypeError, ValueError, OverflowError):
        return None

def age_group(birth_date):
    if not birth_date:
        return "Возраст неизвестен"
    age = (date.today() - birth_date).days // 365
    if age < 18:
        return "до 18"
    if age <= 24:
        return "18–24"
    if age <= 34:
        return "25–34"
    if age <= 44:
        return "35–44"
    if age <= 54:
        return "45–54"
    if age <= 64:
        return "55–64"
    if age <= 74:
        return "65–74"
    return "75+"

def load_data():
    missing_files = [str(path) for path in FILES.values() if not path.exists()]
    if missing_files:
        raise FileNotFoundError(
            "Не найдены исходные файлы:\n" + "\n".join(missing_files)
        )
    message_table = pd.read_excel(FILES["messages"])
    messages = [str(message_table.columns[0])]
    messages.extend(
        message_table.iloc[:, 0].dropna().astype(str).tolist()
    )
    phones = pd.read_excel(FILES["phones"])
    people = pd.read_excel(FILES["names"])
    phones = phones.rename(
        columns={
            phones.columns[0]: "ID",
            phones.columns[1]: "Номер телефона",
        }
    )
    people = people.rename(
        columns={
            people.columns[0]: "ID",
            people.columns[1]: "ФИО",
            people.columns[2]: "Пол",
            people.columns[3]: "Дата рождения",
        }
    )
    phones["ID"] = phones["ID"].astype(str).str.replace(
        r"\.0$", "", regex=True
    )
    people["ID"] = people["ID"].astype(str).str.replace(
        r"\.0$", "", regex=True
    )
    client_ids = sorted(
        set(phones["ID"].dropna()) | set(people["ID"].dropna())
    )
    records = []
    for client_id in client_ids:
        phone_rows = phones[phones["ID"] == client_id]
        person_rows = people[people["ID"] == client_id]
        phone_numbers = list(
            dict.fromkeys(
                normalize_phone(value)
                for value in phone_rows["Номер телефона"]
                if normalize_phone(value)
            )
        )
        valid_people = person_rows[person_rows["ФИО"].notna()].copy()
        if valid_people.empty:
            valid_people = pd.DataFrame(
                [{"ФИО": None, "Пол": None, "Дата рождения": None}]
            )
        for _, person in valid_people.iterrows():
            name = (
                str(person["ФИО"]).strip()
                if pd.notna(person["ФИО"])
                else ""
            )
            gender_value = (
                str(person["Пол"]).strip().upper()
                if pd.notna(person["Пол"])
                else ""
            )
            gender = gender_value if gender_value in ("М", "Ж") else ""
            birth_date = safe_date(person["Дата рождения"])
            name_parts = name.split()
            patronymic = name_parts[-1].lower() if len(name_parts) >= 2 else ""
            gender_check = "Не проверено"
            if (
                gender == "Ж"
                and patronymic.endswith(("ович", "евич", "ич"))
            ):
                gender_check = "Проверить: отчество обычно мужское"
            elif (
                gender == "М"
                and patronymic.endswith(("овна", "евна", "ична", "инична"))
            ):
                gender_check = "Проверить: отчество обычно женское"
            elif not gender:
                gender_check = "Пол не указан/некорректен"
            related_messages = []
            for message in messages:
                message_digits = digits(message)
                id_match = len(client_id) >= 5 and client_id in message_digits
                phone_match = any(
                    phone and phone in message_digits
                    for phone in phone_numbers
                )
                name_match = bool(name) and name.lower() in message.lower()
                if id_match or phone_match or name_match:
                    related_messages.append(message.strip())
            records.append(
                {
                    "id": client_id,
                    "name": name,
                    "gender": gender or "Не указан",
                    "birth": birth_date.isoformat() if birth_date else "",
                    "age_group": age_group(birth_date),
                    "phones": "; ".join(phone_numbers),
                    "comments": " | ".join(dict.fromkeys(related_messages)),
                    "gender_check": gender_check,
                }
            )
    names_by_id = {}
    for record in records:
        if record["name"]:
            names_by_id.setdefault(record["id"], set()).add(record["name"])
    for record in records:
        if len(names_by_id.get(record["id"], set())) > 1:
            record["category"] = "Семейный аккаунт"
        elif record["gender"] == "М":
            record["category"] = "Мужчины"
        elif record["gender"] == "Ж":
            record["category"] = "Женщины"
        else:
            record["category"] = "Не определено"
    return records, messages

def create_db(records):
    with sqlite3.connect(DB) as connection:
        connection.execute(
            """CREATE TABLE IF NOT EXISTS contacts (
                row_id INTEGER PRIMARY KEY AUTOINCREMENT,
                client_id TEXT,
                name TEXT,
                gender TEXT,
                birth TEXT,
                age_group TEXT,
                phones TEXT,
                comments TEXT,
                gender_check TEXT,
                category TEXT
            )"""
        )
        connection.execute("DELETE FROM contacts")
        connection.executemany(
            """INSERT INTO contacts (
                client_id, name, gender, birth, age_group,
                phones, comments, gender_check, category
            ) VALUES (
                :id, :name, :gender, :birth, :age_group,
                :phones, :comments, :gender_check, :category
            )""",
            records,
        )

class PhonebookApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Телефонный справочник")
        self.root.geometry("1180x720")
        self.root.minsize(900, 560)
        self.records, self.messages = load_data()
        create_db(self.records)
        self.filtered = self.records[:]
        self.build_ui()
        self.refresh()

    def build_ui(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure(
            "Treeview",
            rowheight=28,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            font=("Segoe UI", 9, "bold"),
        )
        header = tk.Frame(self.root, bg="#17324d", height=78)
        header.pack(fill="x")
        tk.Label(
            header,
            text="☎",
            font=("Segoe UI Symbol", 30),
            fg="white",
            bg="#17324d",
        ).pack(side="left", padx=(20, 10), pady=10)
        tk.Label(
            header,
            text="ТЕЛЕФОННЫЙ СПРАВОЧНИК",
            font=("Segoe UI", 18, "bold"),
            fg="white",
            bg="#17324d",
        ).pack(side="left")
        tk.Label(
            header,
            text="Поиск • комментарии • контроль качества данных",
            font=("Segoe UI", 10),
            fg="#d7e5f2",
            bg="#17324d",
        ).pack(side="right", padx=20)
        controls = ttk.Frame(self.root, padding=10)
        controls.pack(fill="x")
        ttk.Label(controls, text="Поиск:").pack(side="left")
        self.search_var = tk.StringVar()
        search_entry = ttk.Entry(
            controls,
            textvariable=self.search_var,
            width=35,
        )
        search_entry.pack(side="left", padx=6)
        search_entry.bind("<KeyRelease>", lambda event: self.refresh())
        ttk.Label(controls, text="Категория:").pack(
            side="left",
            padx=(16, 4),
        )
        self.cat_var = tk.StringVar(value="Все")
        category_box = ttk.Combobox(
            controls,
            textvariable=self.cat_var,
            state="readonly",
            values=[
                "Все",
                "Мужчины",
                "Женщины",
                "Семейный аккаунт",
                "Не определено",
            ],
            width=20,
        )
        category_box.pack(side="left")
        category_box.bind(
            "<<ComboboxSelected>>",
            lambda event: self.refresh(),
        )
        ttk.Button(
            controls,
            text="Сбросить",
            command=self.reset_filters,
        ).pack(side="left", padx=8)
        ttk.Button(
            controls,
            text="Статистика",
            command=self.show_stats,
        ).pack(side="right")
        body = ttk.Frame(self.root, padding=(10, 0, 10, 8))
        body.pack(fill="both", expand=True)
        columns = (
            "id",
            "name",
            "gender",
            "birth",
            "phones",
            "category",
            "gender_check",
        )
        self.tree = ttk.Treeview(body, columns=columns, show="headings")
        headings = {
            "id": "ID",
            "name": "ФИО",
            "gender": "Пол",
            "birth": "Дата рождения",
            "phones": "Телефон(ы)",
            "category": "Группа",
            "gender_check": "Проверка пола",
        }
        widths = {
            "id": 75,
            "name": 210,
            "gender": 60,
            "birth": 105,
            "phones": 170,
            "category": 150,
            "gender_check": 240,
        }
        for column in columns:
            self.tree.heading(column, text=headings[column])
            self.tree.column(column, width=widths[column], anchor="w")
        vertical_scrollbar = ttk.Scrollbar(
            body,
            orient="vertical",
            command=self.tree.yview,
        )
        horizontal_scrollbar = ttk.Scrollbar(
            body,
            orient="horizontal",
            command=self.tree.xview,
        )
        self.tree.configure(
            yscrollcommand=vertical_scrollbar.set,
            xscrollcommand=horizontal_scrollbar.set,
        )
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical_scrollbar.grid(row=0, column=1, sticky="ns")
        horizontal_scrollbar.grid(row=1, column=0, sticky="ew")
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)
        self.tree.bind("<<TreeviewSelect>>", self.show_comment)
        bottom = ttk.Frame(self.root, padding=10)
        bottom.pack(fill="x")
        ttk.Label(
            bottom,
            text="Комментарий из службы поддержки:",
        ).pack(anchor="w")
        self.comment = tk.Text(
            bottom,
            height=4,
            wrap="word",
            font=("Segoe UI", 9),
        )
        self.comment.pack(fill="x", pady=(4, 0))
        self.status = ttk.Label(self.root, text="", padding=8)
        self.status.pack(fill="x")

    def reset_filters(self):
        self.search_var.set("")
        self.cat_var.set("Все")
        self.refresh()

    def refresh(self):
        query = self.search_var.get().lower().strip()
        category = self.cat_var.get()
        self.filtered = []
        for record in self.records:
            searchable_text = " ".join(
                [
                    record["id"],
                    record["name"],
                    record["phones"],
                    record["comments"],
                ]
            ).lower()
            if query and query not in searchable_text:
                continue
            if category != "Все" and record["category"] != category:
                continue
            self.filtered.append(record)
        for item in self.tree.get_children():
            self.tree.delete(item)
        for index, record in enumerate(self.filtered):
            self.tree.insert(
                "",
                "end",
                iid=str(index),
                values=(
                    record["id"],
                    record["name"],
                    record["gender"],
                    record["birth"],
                    record["phones"],
                    record["category"],
                    record["gender_check"],
                ),
            )
        self.status.config(
            text=(
                f"Записей: {len(self.filtered)} из {len(self.records)} | "
                f"Сообщений поддержки: {len(self.messages)} | "
                f"База: {DB.name}"
            )
        )

    def show_comment(self, event=None):
        selection = self.tree.selection()
        if not selection:
            return
        record = self.filtered[int(selection[0])]
        self.comment.delete("1.0", "end")
        self.comment.insert(
            "1.0",
            record["comments"] or "Связанных сообщений не найдено.",
        )

    def show_stats(self):
        from collections import Counter
        age_groups = Counter(
            record["age_group"] for record in self.records
        )
        categories = Counter(
            record["category"] for record in self.records
        )
        lines = ["СТАТИСТИКА ПО ВОЗРАСТУ"]
        age_group_names = [
            "до 18",
            "18–24",
            "25–34",
            "35–44",
            "45–54",
            "55–64",
            "65–74",
            "75+",
            "Возраст неизвестен",
        ]
        for group_name in age_group_names:
            lines.append(
                f"{group_name}: {age_groups.get(group_name, 0)}"
            )
        lines.extend(["", "КАТЕГОРИИ АККАУНТОВ"])
        for category, count in categories.items():
            lines.append(f"{category}: {count}")
        lines.extend(
            [
                "",
                "Примечание: возраст рассчитан по дате рождения; "
                "пропущенные/некорректные даты не угадываются.",
            ]
        )
        messagebox.showinfo(
            "Статистика справочника",
            "\n".join(lines),
        )
root = tk.Tk()
try:
    app_icon = tk.PhotoImage(file=str(ROOT / "phone_icon.png"))
    root.iconphoto(True, app_icon)
    root._app_icon = app_icon
except tk.TclError:
    pass
app = PhonebookApp(root)
root.mainloop()
