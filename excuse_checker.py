import sys
import platform
import subprocess
import pandas as pd
from PyQt6.QtWidgets import *

def open_file(path):
    if platform.system() == 'Darwin':
        subprocess.call(['open', path])

class App(QWidget):
    def __init__(self):
        super().__init__()

        self.setWindowTitle("Excuse Checker PRO")
        self.setGeometry(200, 200, 500, 500)

        layout = QVBoxLayout()

        self.load_btn = QPushButton("Загрузить Excel")
        self.load_btn.clicked.connect(self.load_excel)
        layout.addWidget(self.load_btn)

        self.search = QLineEdit()
        self.search.setPlaceholderText("Поиск ФИО")
        self.search.textChanged.connect(self.filter)
        layout.addWidget(self.search)

        self.select_btn = QPushButton("Выбрать все")
        self.select_btn.clicked.connect(self.select_all)
        layout.addWidget(self.select_btn)

        self.scroll = QScrollArea()
        self.inner = QWidget()
        self.vbox = QVBoxLayout(self.inner)
        self.scroll.setWidget(self.inner)
        self.scroll.setWidgetResizable(True)
        layout.addWidget(self.scroll)

        self.run_btn = QPushButton("Сформировать отчёт")
        self.run_btn.clicked.connect(self.process)
        layout.addWidget(self.run_btn)

        self.setLayout(layout)

        self.file = None
        self.checks = []

    def load_excel(self):
        file, _ = QFileDialog.getOpenFileName(self, "Выбери файл", "", "Excel (*.xlsx)")
        if not file:
            return

        self.file = file
        df = pd.read_excel(file, skiprows=1)
        df.columns = df.columns.str.strip()

        for c in self.checks:
            c.deleteLater()
        self.checks.clear()

        for fio in sorted(df["ФИО сотрудника"].dropna().unique()):
            cb = QCheckBox(fio)
            self.vbox.addWidget(cb)
            self.checks.append(cb)

    def filter(self):
        text = self.search.text().lower()
        for c in self.checks:
            c.setHidden(text not in c.text().lower())

    def select_all(self):
        state = not all(c.isChecked() for c in self.checks)
        for c in self.checks:
            c.setChecked(state)

    def process(self):
        try:
            if not self.file:
                QMessageBox.warning(self, "Ошибка", "Нет файла")
                return

            selected = [c.text() for c in self.checks if c.isChecked()]
            if not selected:
                QMessageBox.warning(self, "Ошибка", "Выбери ФИО")
                return

            save, _ = QFileDialog.getSaveFileName(self, "Сохранить", "", "Excel (*.xlsx)")
            if not save:
                return

            df = pd.read_excel(self.file, skiprows=1)
            df.columns = df.columns.str.strip().str.replace("Е", "E")

            drop_cols = ["TOTAL", "Итого", "Оценка до получения компенсации", "Оценка после подключения компенсации"]
            df = df.drop(columns=[c for c in drop_cols if c in df.columns], errors='ignore')

            numeric_cols = [
                "Excuse_500 Mb","Excuse_1 Gb","Excuse_2 Gb",
                "Excuse_100 тг","Excuse на АП по ТП",
                "EX_BASE","EX_MIN_30","EX_MIN_60",
                "EX_1GB_B2B","EX_2GB_B2B","EX_5GB_B2B"
            ]

            for col in numeric_cols:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
                else:
                    df[col] = 0

            df = df[df["ФИО сотрудника"].isin(selected)]

            # ===== ОБЩИЙ =====
            grouped = df.groupby("MSISDN")[numeric_cols].sum()
            grouped["Сотрудники"] = df.groupby("MSISDN")["ФИО сотрудника"].apply(lambda x: ", ".join(sorted(set(x))))
            grouped["TOTAL Excuse"] = grouped[numeric_cols].sum(axis=1)
            grouped.reset_index(inplace=True)

            # ===== ТОП =====
            top = df.groupby(["Группа","ФИО сотрудника"])[numeric_cols].sum()
            top["TOTAL Excuse"] = top[numeric_cols].sum(axis=1)
            top["MSISDN"] = df.groupby("ФИО сотрудника")["MSISDN"].apply(lambda x: ", ".join(set(x.astype(str))))
            top = top.sort_values(by="TOTAL Excuse", ascending=False).reset_index()

            # ===== СОТРУДНИКИ =====
            emp = df.groupby(["Группа","ФИО сотрудника"])[numeric_cols].sum()
            emp["TOTAL Excuse"] = emp[numeric_cols].sum(axis=1)
            emp = emp.sort_values(by="TOTAL Excuse", ascending=False).reset_index()

            # ===== ГРУППЫ =====
            grp = df.groupby("Группа")[numeric_cols].sum()
            grp["TOTAL Excuse"] = grp[numeric_cols].sum(axis=1)
            grp = grp.sort_values(by="TOTAL Excuse", ascending=False).reset_index()

            # ===== ПОВТОРЫ =====
            repeats = df.groupby("MSISDN").size().reset_index(name="Количество")
            repeats = repeats[repeats["Количество"] > 1]

            with pd.ExcelWriter(save, engine="xlsxwriter") as writer:
                grouped.to_excel(writer, sheet_name="Общий", index=False)
                top.to_excel(writer, sheet_name="ТОП сотрудники", index=False)
                emp.to_excel(writer, sheet_name="По сотрудникам", index=False)
                grp.to_excel(writer, sheet_name="По группам", index=False)
                repeats.to_excel(writer, sheet_name="Повторы", index=False)

            open_file(save)
            QMessageBox.information(self, "Готово", "Отчёт готов")

        except Exception as e:
            import traceback
            with open("error_log.txt", "w") as f:
                f.write(traceback.format_exc())
            QMessageBox.critical(self, "Ошибка", str(e))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    w = App()
    w.show()
    sys.exit(app.exec())