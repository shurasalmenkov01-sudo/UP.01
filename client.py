import sys
import requests
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QTableWidget, QTableWidgetItem, QPushButton,
    QLineEdit, QLabel, QComboBox, QSpinBox, QDoubleSpinBox,
    QDateEdit, QMessageBox, QFileDialog, QHeaderView, QGroupBox, QFormLayout
)
from PyQt6.QtCore import QDate

API_URL = "http://127.0.0.1:8000/api"


class MuseumClientApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Электронные абонементы музея — АРМ сотрудника")
        self.resize(1100, 680)

        self.tabs = QTabWidget()
        self.setCentralWidget(self.tabs)

        self.init_halls_tab()
        self.init_exhibits_tab()
        self.init_passes_tab()
        self.init_reports_tab()

        self.refresh_all()

    # ================= ВКЛАДКА 1: ЗАЛЫ МУЗЕЯ =================
    def init_halls_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)

        form_group = QGroupBox("Добавить новый зал")
        form_layout = QHBoxLayout(form_group)

        self.hall_num_input = QLineEdit()
        self.hall_num_input.setPlaceholderText("Номер зала (напр. Зал №1)")

        self.hall_title_input = QLineEdit()
        self.hall_title_input.setPlaceholderText("Название экспозиции")

        self.hall_floor_input = QSpinBox()
        self.hall_floor_input.setRange(1, 10)
        self.hall_floor_input.setPrefix("Этаж: ")

        self.hall_cap_input = QSpinBox()
        self.hall_cap_input.setRange(5, 500)
        self.hall_cap_input.setValue(30)
        self.hall_cap_input.setPrefix("Вместимость: ")

        btn_add_hall = QPushButton("Добавить зал")
        btn_add_hall.clicked.connect(self.add_hall)

        form_layout.addWidget(self.hall_num_input)
        form_layout.addWidget(self.hall_title_input)
        form_layout.addWidget(self.hall_floor_input)
        form_layout.addWidget(self.hall_cap_input)
        form_layout.addWidget(btn_add_hall)
        layout.addWidget(form_group)

        self.halls_table = QTableWidget(0, 5)
        self.halls_table.setHorizontalHeaderLabels(
            ["ID", "Номер зала", "Название", "Этаж", "Вместимость"]
        )
        self.halls_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Stretch
        )
        layout.addWidget(self.halls_table)

        btn_bar = QHBoxLayout()
        btn_refresh = QPushButton("Обновить список")
        btn_refresh.clicked.connect(self.load_halls)

        btn_del = QPushButton("Удалить выбранный зал")
        btn_del.clicked.connect(self.delete_hall)

        btn_bar.addWidget(btn_refresh)
        btn_bar.addWidget(btn_del)
        layout.addLayout(btn_bar)

        self.tabs.addTab(tab, "1. Залы музея")

    # ================= ВКЛАДКА 2: КАТАЛОГ ЭКСПОНАТОВ =================
    def init_exhibits_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)

        search_bar = QHBoxLayout()
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Поиск по названию или автору...")
        self.search_input.textChanged.connect(self.load_exhibits)

        self.filter_hall_combo = QComboBox()
        self.filter_hall_combo.currentIndexChanged.connect(self.load_exhibits)

        btn_import = QPushButton("Импорт из Excel (.xlsx)")
        btn_import.clicked.connect(self.import_exhibits_xlsx)

        search_bar.addWidget(QLabel("Поиск:"))
        search_bar.addWidget(self.search_input)
        search_bar.addWidget(QLabel("Зал:"))
        search_bar.addWidget(self.filter_hall_combo)
        search_bar.addWidget(btn_import)
        layout.addLayout(search_bar)

        add_group = QGroupBox("Новый экспонат")
        add_layout = QHBoxLayout(add_group)

        self.ex_inv_input = QLineEdit()
        self.ex_inv_input.setPlaceholderText("Инв. номер (напр. ИНВ-001)")

        self.ex_name_input = QLineEdit()
        self.ex_name_input.setPlaceholderText("Наименование экспоната")

        self.ex_author_input = QLineEdit()
        self.ex_author_input.setPlaceholderText("Автор")

        self.ex_year_input = QLineEdit()
        self.ex_year_input.setPlaceholderText("Год / эпоха")

        self.ex_hall_combo = QComboBox()

        btn_add_ex = QPushButton("Добавить")
        btn_add_ex.clicked.connect(self.add_exhibit)

        add_layout.addWidget(self.ex_inv_input)
        add_layout.addWidget(self.ex_name_input)
        add_layout.addWidget(self.ex_author_input)
        add_layout.addWidget(self.ex_year_input)
        add_layout.addWidget(self.ex_hall_combo)
        add_layout.addWidget(btn_add_ex)
        layout.addWidget(add_group)

        self.exhibits_table = QTableWidget(0, 6)
        self.exhibits_table.setHorizontalHeaderLabels(
            ["ID", "Инв. №", "Наименование", "Автор", "Год / Эпоха", "ID Зала"]
        )
        self.exhibits_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Stretch
        )
        layout.addWidget(self.exhibits_table)

        btn_del_ex = QPushButton("Удалить выбранный экспонат")
        btn_del_ex.clicked.connect(self.delete_exhibit)
        layout.addWidget(btn_del_ex)

        self.tabs.addTab(tab, "2. Каталог экспонатов")

    # ================= ВКЛАДКА 3: АБОНЕМЕНТЫ И ПОСЕЩЕНИЯ =================
    def init_passes_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)

        sell_group = QGroupBox("Оформление электронного абонемента")
        sell_layout = QHBoxLayout(sell_group)

        self.pass_visitor_input = QLineEdit()
        self.pass_visitor_input.setPlaceholderText("ФИО посетителя")

        self.pass_cat_combo = QComboBox()
        self.pass_cat_combo.addItems(
            ["Стандартный", "Льготный", "Семейный", "VIP"]
        )

        self.pass_hall_combo = QComboBox()

        self.pass_visits_input = QSpinBox()
        self.pass_visits_input.setRange(1, 50)
        self.pass_visits_input.setValue(5)
        self.pass_visits_input.setPrefix("Посещений: ")

        self.pass_price_input = QDoubleSpinBox()
        self.pass_price_input.setRange(0, 100000)
        self.pass_price_input.setValue(1500)
        self.pass_price_input.setSuffix(" руб.")

        self.pass_date_input = QDateEdit()
        self.pass_date_input.setDate(QDate.currentDate().addMonths(1))
        self.pass_date_input.setCalendarPopup(True)

        btn_sell = QPushButton("Оформить абонемент")
        btn_sell.clicked.connect(self.create_pass)

        sell_layout.addWidget(self.pass_visitor_input)
        sell_layout.addWidget(self.pass_cat_combo)
        sell_layout.addWidget(self.pass_hall_combo)
        sell_layout.addWidget(self.pass_visits_input)
        sell_layout.addWidget(self.pass_price_input)
        sell_layout.addWidget(self.pass_date_input)
        sell_layout.addWidget(btn_sell)
        layout.addWidget(sell_group)

        self.passes_table = QTableWidget(0, 8)
        self.passes_table.setHorizontalHeaderLabels([
            "ID", "Код", "ФИО посетителя", "Категория",
            "ID Зала", "Действует до", "Остаток посещений", "Цена (руб.)"
        ])
        self.passes_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Stretch
        )
        layout.addWidget(self.passes_table)

        action_bar = QHBoxLayout()
        btn_checkin = QPushButton("Отметить посещение (-1)")
        btn_checkin.clicked.connect(self.register_visit)

        btn_print_pass = QPushButton("Печать абонемента (.docx)")
        btn_print_pass.clicked.connect(self.export_pass_docx)

        btn_del_pass = QPushButton("Аннулировать (удалить)")
        btn_del_pass.clicked.connect(self.delete_pass)

        action_bar.addWidget(btn_checkin)
        action_bar.addWidget(btn_print_pass)
        action_bar.addWidget(btn_del_pass)
        layout.addLayout(action_bar)

        self.tabs.addTab(tab, "3. Абонементы и посещения")

    # ================= ВКЛАДКА 4: ОТЧЁТЫ И ПЕЧАТЬ =================
    def init_reports_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)

        group = QGroupBox("Формирование выходных документов")
        form = QFormLayout(group)

        btn_stats_xlsx = QPushButton(
            "Сформировать статистику посещений по залам (.xlsx)"
        )
        btn_stats_xlsx.clicked.connect(self.export_stats_xlsx)
        form.addRow("Сводный отчёт по продажам и залам:", btn_stats_xlsx)

        self.report_hall_combo = QComboBox()
        btn_excursion_pdf = QPushButton(
            "Сформировать экскурсионный листок (.pdf)"
        )
        btn_excursion_pdf.clicked.connect(self.export_excursion_pdf)

        pdf_box = QHBoxLayout()
        pdf_box.addWidget(self.report_hall_combo)
        pdf_box.addWidget(btn_excursion_pdf)
        form.addRow("Экскурсионный листок по выбранному залу:", pdf_box)

        layout.addWidget(group)
        layout.addStretch()
        self.tabs.addTab(tab, "4. Отчёты и печать")

    # ================= МЕТОДЫ API =================
    def refresh_all(self):
        self.load_halls()
        self.load_exhibits()
        self.load_passes()

    def load_halls(self):
        try:
            resp = requests.get(f"{API_URL}/halls")
            resp.raise_for_status()
            halls = resp.json()
            self.halls_table.setRowCount(0)

            self.filter_hall_combo.blockSignals(True)
            self.filter_hall_combo.clear()
            self.filter_hall_combo.addItem("Все залы", None)

            self.ex_hall_combo.clear()
            self.pass_hall_combo.clear()
            self.report_hall_combo.clear()

            for h in halls:
                row = self.halls_table.rowCount()
                self.halls_table.insertRow(row)
                self.halls_table.setItem(
                    row, 0, QTableWidgetItem(str(h["id"]))
                )
                self.halls_table.setItem(
                    row, 1, QTableWidgetItem(str(h["hall_number"]))
                )
                self.halls_table.setItem(
                    row, 2, QTableWidgetItem(str(h["title"]))
                )
                self.halls_table.setItem(
                    row, 3, QTableWidgetItem(str(h["floor"]))
                )
                self.halls_table.setItem(
                    row, 4, QTableWidgetItem(str(h["capacity"]))
                )

                label = f"{h['hall_number']} — {h['title']}"
                self.filter_hall_combo.addItem(label, h["id"])
                self.ex_hall_combo.addItem(label, h["id"])
                self.pass_hall_combo.addItem(label, h["id"])
                self.report_hall_combo.addItem(label, h["id"])

            self.filter_hall_combo.blockSignals(False)
        except Exception as e:
            QMessageBox.critical(
                self,
                "Ошибка связи",
                f"Не удалось получить данные с сервера:\n{e}"
            )

    def add_hall(self):
        data = {
            "hall_number": self.hall_num_input.text().strip(),
            "title": self.hall_title_input.text().strip(),
            "floor": self.hall_floor_input.value(),
            "capacity": self.hall_cap_input.value(),
            "is_open": True
        }
        if not data["hall_number"] or not data["title"]:
            QMessageBox.warning(
                self, "Внимание", "Заполните номер и название зала!"
            )
            return

        resp = requests.post(f"{API_URL}/halls", json=data)
        if resp.status_code == 201:
            self.hall_num_input.clear()
            self.hall_title_input.clear()
            self.load_halls()
        else:
            QMessageBox.warning(self, "Ошибка", resp.text)

    def delete_hall(self):
        row = self.halls_table.currentRow()
        if row < 0:
            return
        hall_id = self.halls_table.item(row, 0).text()
        requests.delete(f"{API_URL}/halls/{hall_id}")
        self.load_halls()
        self.load_exhibits()

    def load_exhibits(self):
        try:
            params = {}
            q = self.search_input.text().strip()
            hall_id = self.filter_hall_combo.currentData()
            if q:
                params["search"] = q
            if hall_id:
                params["hall_id"] = hall_id

            resp = requests.get(f"{API_URL}/exhibits", params=params)
            exhibits = resp.json()
            self.exhibits_table.setRowCount(0)

            for ex in exhibits:
                row = self.exhibits_table.rowCount()
                self.exhibits_table.insertRow(row)
                self.exhibits_table.setItem(
                    row, 0, QTableWidgetItem(str(ex["id"]))
                )
                self.exhibits_table.setItem(
                    row, 1, QTableWidgetItem(str(ex["inv_number"]))
                )
                self.exhibits_table.setItem(
                    row, 2, QTableWidgetItem(str(ex["name"]))
                )
                self.exhibits_table.setItem(
                    row, 3, QTableWidgetItem(str(ex.get("author") or ""))
                )
                self.exhibits_table.setItem(
                    row, 4,
                    QTableWidgetItem(str(ex.get("creation_year") or ""))
                )
                self.exhibits_table.setItem(
                    row, 5, QTableWidgetItem(str(ex["hall_id"]))
                )
        except Exception as e:
            print("Ошибка загрузки экспонатов:", e)

    def add_exhibit(self):
        hall_id = self.ex_hall_combo.currentData()
        if not hall_id:
            QMessageBox.warning(
                self, "Внимание", "Сначала создайте хотя бы один зал!"
            )
            return

        data = {
            "inv_number": self.ex_inv_input.text().strip(),
            "name": self.ex_name_input.text().strip(),
            "author": self.ex_author_input.text().strip(),
            "creation_year": self.ex_year_input.text().strip(),
            "hall_id": hall_id
        }
        if not data["inv_number"] or not data["name"]:
            QMessageBox.warning(
                self, "Внимание",
                "Укажите инвентарный номер и название!"
            )
            return

        resp = requests.post(f"{API_URL}/exhibits", json=data)
        if resp.status_code == 201:
            self.ex_inv_input.clear()
            self.ex_name_input.clear()
            self.ex_author_input.clear()
            self.ex_year_input.clear()
            self.load_exhibits()
        else:
            QMessageBox.warning(self, "Ошибка", resp.text)

    def delete_exhibit(self):
        row = self.exhibits_table.currentRow()
        if row < 0:
            return
        ex_id = self.exhibits_table.item(row, 0).text()
        requests.delete(f"{API_URL}/exhibits/{ex_id}")
        self.load_exhibits()

    def import_exhibits_xlsx(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Выберите каталог (.xlsx)", "", "Excel Files (*.xlsx)"
        )
        if not file_path:
            return

        with open(file_path, "rb") as f:
            resp = requests.post(
                f"{API_URL}/exhibits/import", files={"file": f}
            )

        if resp.status_code == 200:
            res = resp.json()
            QMessageBox.information(
                self, "Успех",
                f"Импортировано записей: {res.get('imported', 0)}"
            )
            self.load_exhibits()
        else:
            QMessageBox.warning(
                self, "Ошибка", f"Ошибка импорта: {resp.text}"
            )

    def load_passes(self):
        try:
            resp = requests.get(f"{API_URL}/passes")
            passes = resp.json()
            self.passes_table.setRowCount(0)

            for p in passes:
                row = self.passes_table.rowCount()
                self.passes_table.insertRow(row)
                self.passes_table.setItem(
                    row, 0, QTableWidgetItem(str(p["id"]))
                )
                self.passes_table.setItem(
                    row, 1, QTableWidgetItem(str(p["pass_code"]))
                )
                self.passes_table.setItem(
                    row, 2, QTableWidgetItem(str(p["visitor_name"]))
                )
                self.passes_table.setItem(
                    row, 3, QTableWidgetItem(str(p["category"]))
                )
                self.passes_table.setItem(
                    row, 4, QTableWidgetItem(str(p["hall_id"]))
                )
                self.passes_table.setItem(
                    row, 5, QTableWidgetItem(str(p["valid_until"]))
                )
                self.passes_table.setItem(
                    row, 6, QTableWidgetItem(str(p["visits_left"]))
                )
                self.passes_table.setItem(
                    row, 7, QTableWidgetItem(str(p["price"]))
                )
        except Exception as e:
            print("Ошибка загрузки абонементов:", e)

    def create_pass(self):
        hall_id = self.pass_hall_combo.currentData()
        visitor = self.pass_visitor_input.text().strip()
        if not hall_id or not visitor:
            QMessageBox.warning(
                self, "Внимание", "Укажите ФИО посетителя и зал!"
            )
            return

        data = {
            "visitor_name": visitor,
            "category": self.pass_cat_combo.currentText(),
            "hall_id": hall_id,
            "visits_left": self.pass_visits_input.value(),
            "valid_until": self.pass_date_input.date().toString("yyyy-MM-dd"),
            "price": self.pass_price_input.value()
        }

        resp = requests.post(f"{API_URL}/passes", json=data)
        if resp.status_code == 201:
            self.pass_visitor_input.clear()
            self.load_passes()
        else:
            QMessageBox.warning(self, "Ошибка", resp.text)

    def register_visit(self):
        row = self.passes_table.currentRow()
        if row < 0:
            QMessageBox.warning(
                self, "Внимание", "Выберите абонемент в таблице!"
            )
            return

        pass_id = self.passes_table.item(row, 0).text()
        resp = requests.put(f"{API_URL}/passes/{pass_id}/checkin")
        if resp.status_code == 200:
            self.load_passes()
        else:
            QMessageBox.warning(
                self, "Отказ",
                f"Невозможно отметить посещение: {resp.text}"
            )

    def delete_pass(self):
        row = self.passes_table.currentRow()
        if row < 0:
            return
        pass_id = self.passes_table.item(row, 0).text()
        requests.delete(f"{API_URL}/passes/{pass_id}")
        self.load_passes()

    def export_pass_docx(self):
        row = self.passes_table.currentRow()
        if row < 0:
            QMessageBox.warning(
                self, "Внимание", "Выберите абонемент для печати!"
            )
            return

        pass_id = self.passes_table.item(row, 0).text()
        save_path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить абонемент",
            f"Abonement_{pass_id}.docx", "Word (*.docx)"
        )
        if save_path:
            resp = requests.get(f"{API_URL}/reports/pass/{pass_id}")
            if resp.status_code == 200:
                with open(save_path, "wb") as f:
                    f.write(resp.content)
                QMessageBox.information(
                    self, "Готово",
                    "Абонемент сохранён в формате .docx!"
                )

    def export_stats_xlsx(self):
        save_path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить статистику",
            "Statistika_zalov.xlsx", "Excel (*.xlsx)"
        )
        if save_path:
            resp = requests.get(f"{API_URL}/reports/stats")
            if resp.status_code == 200:
                with open(save_path, "wb") as f:
                    f.write(resp.content)
                QMessageBox.information(
                    self, "Готово",
                    "Статистика сохранена в формате .xlsx!"
                )

    def export_excursion_pdf(self):
        hall_id = self.report_hall_combo.currentData()
        if not hall_id:
            return

        save_path, _ = QFileDialog.getSaveFileName(
            self, "Сохранить экскурсионный листок",
            f"Excursion_hall_{hall_id}.pdf", "PDF (*.pdf)"
        )
        if save_path:
            resp = requests.get(
                f"{API_URL}/reports/excursion/{hall_id}"
            )
            if resp.status_code == 200:
                with open(save_path, "wb") as f:
                    f.write(resp.content)
                QMessageBox.information(
                    self, "Готово",
                    "Экскурсионный листок сохранён в формате .pdf!"
                )


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MuseumClientApp()
    window.show()
    sys.exit(app.exec())