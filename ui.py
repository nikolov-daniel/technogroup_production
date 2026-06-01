import sys
import os
import re
import time
import subprocess
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, 
    QLineEdit, QListWidget, QPushButton, QMessageBox, QLabel, 
    QTextEdit, QAbstractItemView, QInputDialog, QScrollArea
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QImage, QPixmap
from dotenv import load_dotenv

load_dotenv()
import main  # Импорт на логиката од main.py
import fitz 

class ProjectWorker(QThread):
    log_signal = pyqtSignal(str) 
    finished_signal = pyqtSignal(object) # Променето во object за да праќа листа или стринг

    def __init__(self, task_type, project, search_term=None):
        super().__init__()
        self.task_type = task_type
        self.project = project
        self.search_term = search_term

    def run(self):
        try:
            if self.task_type == "UPDATE_EXCEL":
                self.log_signal.emit(f"🔍 Analyzing PDFs for project {self.project}...")
                _, pdf_list = main.get_all_pdf_filenames(main.PROJECTS_PATH, self.project)
                keywords = main.get_keywords_from_txt_files(main.SEARCH_PATH_PDF)
                # Овде се наоѓаат ЦИНК броевите
                _, _, _, zinc_nums = main.search_through_pdf(pdf_list, main.PROJECTS_PATH, self.project, keywords)
                self.log_signal.emit(f"✅ Found {len(zinc_nums)} zinc project numbers.")
                self.log_signal.emit(f"📊 Creating prepared Excel file...")
                main.update_excel_file(main.PROJECTS_PATH, self.project, zinc_nums)
                self.finished_signal.emit("Excel processed and prepared file created!")

            elif self.task_type == "UPDATE_PDF_NUMBERS":
                self.log_signal.emit(f"✍️ Preparing data for PDF updates...")
                _, pdf_list = main.get_all_pdf_filenames(main.PROJECTS_PATH, self.project)
                keywords = main.get_keywords_from_txt_files(main.SEARCH_PATH_PDF)
                _, _, _, zinc_nums = main.search_through_pdf(pdf_list, main.PROJECTS_PATH, self.project, keywords)
                
                self.log_signal.emit(f"📊 Fetching quantities from Excel...")
                qty_map = main.update_excel_file(main.PROJECTS_PATH, self.project, zinc_nums)
                
                if not qty_map:
                    self.log_signal.emit("❌ Could not retrieve quantities from Excel.")
                    self.finished_signal.emit("Error: Excel data not available.")
                    return

                self.log_signal.emit(f"✍️ Adding Project Number and Quantities to PDFs...")
                for pdf in pdf_list:
                    pdf_path = os.path.join(main.PROJECTS_PATH, self.project, "drawings", pdf)
                    main.add_project_number_to_pdf(pdf_path, self.project, qty_map)
                    self.log_signal.emit(f"Updated: {pdf}")
                self.finished_signal.emit("All PDFs updated with Project Number and Quantities!")

            elif self.task_type == "SEARCH_CONTENT":
                self.log_signal.emit(f"🔍 Searching inside PDFs for: '{self.search_term}'...")
                _, pdf_list = main.get_all_pdf_filenames(main.PROJECTS_PATH, self.project)
                # Користиме истата функција како за ЦИНК, но со твојот збор
                found_pdfs, _, _, _ = main.search_through_pdf(pdf_list, main.PROJECTS_PATH, self.project, [self.search_term])
                self.finished_signal.emit(found_pdfs) # Праќаме листа од фајлови

        except Exception as e:
            self.finished_signal.emit(f"❌ Error: {str(e)}")


class ProjectManager(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Project PDF & Excel Manager")
        self.resize(1600, 850)
        self.current_project = None
        self.all_projects = []
        self.all_pdfs = []
        self.init_ui()
        self.load_projects()

    def init_ui(self):
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        main_layout = QVBoxLayout(main_widget)
        top_layout = QHBoxLayout()

        # --- ЛЕВ ПАНЕЛ (PROJECTS) ---
        left_panel = QVBoxLayout()
        self.project_search = QLineEdit()
        self.project_search.setPlaceholderText("Search Project (contains)...")
        self.project_search.textChanged.connect(self.filter_projects)
        self.project_list = QListWidget()
        self.project_list.itemClicked.connect(self.on_project_selected)
        self.project_list.itemDoubleClicked.connect(self.open_project_folder_from_item) 
        self.btn_refresh = QPushButton("🔄 Refresh Projects List")
        self.btn_refresh.clicked.connect(self.load_projects)
        self.btn_create_project = QPushButton("➕ Create Project")
        self.btn_create_project.clicked.connect(self.run_create_project)
        self.btn_open_project = QPushButton("📂 Open Project Folder")
        self.btn_open_project.clicked.connect(self.open_project_folder)
        self.btn_open_project.setDisabled(True)
        self.btn_extract_files = QPushButton("📦 Extract ZIP to Drawings")
        self.btn_extract_files.clicked.connect(self.run_extract_files)
        self.btn_extract_files.setDisabled(True)
        self.btn_create_packing = QPushButton("📋 Create Packing List")
        self.btn_create_packing.clicked.connect(self.run_packing_list)
        self.btn_create_packing.setDisabled(True)

        left_panel.addWidget(QLabel("<b>Projects</b>"))
        left_panel.addWidget(self.project_search)
        left_panel.addWidget(self.project_list)
        left_panel.addWidget(self.btn_refresh)
        left_panel.addWidget(self.btn_create_project)
        left_panel.addWidget(self.btn_open_project)
        left_panel.addWidget(self.btn_extract_files)
        left_panel.addWidget(self.btn_create_packing)
        top_layout.addLayout(left_panel, 1)
        
        # --- СРЕДЕН ПАНЕЛ (EXCEL & STEPS) ---
        center_panel = QVBoxLayout()
        self.btn_open_excel = QPushButton("Open Excel")
        self.btn_open_excel.clicked.connect(self.open_excel)
        self.btn_open_excel.setDisabled(True)
        self.btn_update_excel = QPushButton("Update Excel (PDF Search)")
        self.btn_update_excel.clicked.connect(self.run_update_excel)
        self.btn_update_excel.setDisabled(True)
        self.excel_list = QListWidget()
        self.excel_list.itemDoubleClicked.connect(self.open_excel_double_click)
        center_panel.addWidget(QLabel("<b>Excel Management</b>"))
        center_panel.addWidget(self.btn_open_excel)
        center_panel.addWidget(self.btn_update_excel)
        center_panel.addWidget(self.excel_list)
        center_panel.addSpacing(20) 
        self.btn_open_step = QPushButton("Open Step")
        self.btn_open_step.clicked.connect(self.open_step_file)
        self.btn_open_step.setDisabled(True)
        self.steps_list = QListWidget()
        self.steps_list.itemDoubleClicked.connect(self.open_step_file)
        center_panel.addWidget(QLabel("<b>Project Steps (from Drawings)</b>"))
        center_panel.addWidget(self.btn_open_step)
        center_panel.addWidget(self.steps_list)
        top_layout.addLayout(center_panel, 1)

        # --- ДЕСЕН ПАНЕЛ (PDF LIST) ---
        right_panel = QVBoxLayout()
        
        # НОВО: Content Search (Пребарување по содржина)
        content_search_box = QHBoxLayout()
        self.pdf_content_search = QLineEdit()
        self.pdf_content_search.setPlaceholderText("Search text inside PDFs...")
        self.btn_search_content = QPushButton("🔍 Search")
        self.btn_search_content.clicked.connect(self.run_pdf_content_search)
        content_search_box.addWidget(self.pdf_content_search)
        content_search_box.addWidget(self.btn_search_content)
        
        self.pdf_search = QLineEdit()
        self.pdf_search.setPlaceholderText("Filter by filename...")
        self.pdf_search.textChanged.connect(self.filter_pdfs)
        self.pdf_list = QListWidget()
        self.pdf_list.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.pdf_list.itemDoubleClicked.connect(self.open_pdf)
        self.pdf_list.currentItemChanged.connect(self.update_pdf_preview)
        
        self.btn_open_pdf = QPushButton("Open Selected PDF")
        self.btn_open_pdf.clicked.connect(self.open_pdf)
        self.btn_open_pdf.setDisabled(True)
        self.btn_open_cad = QPushButton("Open DWG/DXF")
        self.btn_open_cad.clicked.connect(self.open_cad_file)
        self.btn_open_cad.setDisabled(True)
        self.btn_update_pdf_nums = QPushButton("Add Project Numbers to PDFs")
        self.btn_update_pdf_nums.clicked.connect(self.run_update_pdf_nums)
        self.btn_update_pdf_nums.setDisabled(True)
        self.btn_print_selected = QPushButton("Print Selected")
        self.btn_print_selected.clicked.connect(self.print_selected_pdfs)
        self.btn_print_selected.setDisabled(True)
        self.btn_print_all = QPushButton("Print All PDFs")
        self.btn_print_all.clicked.connect(self.print_all_pdfs)
        self.btn_print_all.setDisabled(True)
        
        right_panel.addWidget(QLabel("<b>PDF Management</b>"))
        right_panel.addLayout(content_search_box)
        right_panel.addWidget(self.pdf_search)
        right_panel.addWidget(self.pdf_list)
        right_panel.addWidget(self.btn_open_pdf)
        right_panel.addWidget(self.btn_open_cad)
        right_panel.addWidget(self.btn_update_pdf_nums)
        right_panel.addWidget(self.btn_print_selected)
        right_panel.addWidget(self.btn_print_all)
        top_layout.addLayout(right_panel, 1)

        # --- ПРЕВЈЕВ ПАНЕЛ ---
        preview_panel = QVBoxLayout()
        preview_panel.addWidget(QLabel("<b>PDF Preview</b>"))
        self.pdf_preview_label = QLabel("Select a PDF to preview")
        self.pdf_preview_label.setAlignment(Qt.AlignCenter)
        self.pdf_preview_label.setStyleSheet("background-color: #ddd; border: 1px solid #999; border-radius: 5px;")
        self.pdf_preview_label.setMinimumWidth(400)
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setWidget(self.pdf_preview_label)
        preview_panel.addWidget(self.scroll_area)
        top_layout.addLayout(preview_panel, 2)

        main_layout.addLayout(top_layout)
        self.log_console = QTextEdit()
        self.log_console.setReadOnly(True)
        self.log_console.setStyleSheet("background-color: #1e1e1e; color: #00ff00; font-family: Consolas;")
        main_layout.addWidget(QLabel("<b>Program Activity Log:</b>"))
        main_layout.addWidget(self.log_console)

    # ------------------------------------------------------------------
    # НОВИ ФУНКЦИИ ЗА ПРЕБАРУВАЊЕ ПО СОДРЖИНА
    # ------------------------------------------------------------------
    def run_pdf_content_search(self):
        term = self.pdf_content_search.text().strip()
        if not term:
            QMessageBox.warning(self, "Search", "Please enter a search term.")
            return
        if not self.current_project:
            QMessageBox.warning(self, "Search", "Please select a project first.")
            return

        self.log(f"🚀 Starting content search for '{term}'...")
        self.btn_search_content.setEnabled(False)
        
        self.worker = ProjectWorker("SEARCH_CONTENT", self.current_project, search_term=term)
        self.worker.log_signal.connect(self.log)
        self.worker.finished_signal.connect(self.on_search_finished)
        self.worker.start()

    def on_search_finished(self, results):
        self.btn_search_content.setEnabled(True)
        
        # Ако резултатот е листа од фајлови
        if isinstance(results, list):
            self.update_list(self.pdf_list, results)
            self.log(f"✅ Search complete. {len(results)} files found.")
            if results:
                self.btn_open_pdf.setEnabled(True)
                self.btn_print_selected.setEnabled(True)
        else:
            # Ако е стринг, тогаш е грешка
            self.log(f"❌ Search failed: {results}")
            QMessageBox.critical(self, "Search Error", results)

    def update_pdf_preview(self, current, previous):
        if current is None or not self.current_project:
            return
        pdf_filename = current.text()
        pdf_path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings", pdf_filename)
        try:
            doc = fitz.open(pdf_path)
            page = doc.load_page(0)
            pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5)) 
            fmt = QImage.Format_RGBA8888 if pix.alpha else QImage.Format_RGB888
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, fmt)
            pixmap = QPixmap.fromImage(img)
            scaled_pixmap = pixmap.scaled(self.pdf_preview_label.size(), Qt.KeepAspectRatio, Qt.SmoothTransformation)
            self.pdf_preview_label.setPixmap(scaled_pixmap)
            self.pdf_preview_label.setText("")
            doc.close()
        except Exception as e:
            self.pdf_preview_label.setText("Unable to preview PDF")

    # ------------------------------------------------------------------
    # ОСТАНАТОК ОД ФУНКЦИИТЕ (Без промени)
    # ------------------------------------------------------------------
    def run_create_project(self):
        project_name, ok = QInputDialog.getText(self, "New Project", "Enter Project Name/Number:")
        if ok and project_name:
            success = main.create_project_folders(main.PROJECTS_PATH, project_name)
            if success:
                self.log(f"✅ Project {project_name} created successfully.")
                msg = QMessageBox(self)
                msg.setWindowTitle("Project Created")
                msg.setText(f"Project folders for '{project_name}' have been created!")
                msg.setInformativeText("Please put the project ZIP file into the 'pristignato' folder.")
                msg.setIcon(QMessageBox.Information)
                msg.addButton(QMessageBox.Ok)
                open_folder_btn = msg.addButton("Open Pristignato Folder", QMessageBox.ActionRole)
                msg.exec_()
                if msg.clickedButton() == open_folder_btn:
                    pristignato_path = os.path.join(main.PROJECTS_PATH, project_name, "pristignato")
                    if os.path.exists(pristignato_path):
                        try: os.startfile(pristignato_path)
                        except Exception as e: QMessageBox.critical(self, "Error", f"Error: {e}")
                self.load_projects()
            else:
                QMessageBox.warning(self, "Error", "Project already exists.")

    def run_extract_files(self):
        self.log(f"📦 Extracting files for project {self.current_project}...")
        success, message = main.extract_project_files(main.PROJECTS_PATH, self.current_project)
        if success:
            self.log(f"✅ {message}")
            QMessageBox.information(self, "Extraction", message)
            self.load_pdf_files()
        else:
            self.log(f"❌ Extraction error: {message}")
            QMessageBox.warning(self, "Error", message)

    def run_packing_list(self):
        self.log(f"📋 Generating packing list for {self.current_project}...")
        success = main.generate_packing_list_logic(main.PROJECTS_PATH, self.current_project)
        if success:
            self.log("✅ Packing list created successfully.")
            msg = QMessageBox(self)
            msg.setWindowTitle("Success")
            msg.setText("Packing list created successfully.")
            msg.setIcon(QMessageBox.Information)
            msg.addButton(QMessageBox.Ok)
            open_btn = msg.addButton("Open Packing List", QMessageBox.ActionRole)
            msg.exec_()
            if msg.clickedButton() == open_btn:
                folder_path = os.path.join(main.PROJECTS_PATH, self.current_project, "packing_list")
                try:
                    if os.path.exists(folder_path):
                        files = [os.path.join(folder_path, f) for f in os.listdir(folder_path) if f.lower().endswith(".pdf")]
                        if files: os.startfile(max(files, key=os.path.getmtime))
                except Exception as e: QMessageBox.critical(self, "Error", f"Error: {e}")
        else:
            QMessageBox.warning(self, "Error", "An error occurred.")

    def open_project_folder(self):
        path = os.path.join(main.PROJECTS_PATH, self.current_project)
        if os.path.exists(path): os.startfile(path)

    def on_project_selected(self, item):
        self.current_project = item.text()
        self.log(f"Project selected: {self.current_project}")
        self.excel_list.clear()
        self.pdf_list.clear()
        self.steps_list.clear()
        self.pdf_preview_label.setPixmap(QPixmap())
        self.pdf_preview_label.setText("Select a PDF to preview")
        self.btn_open_excel.setEnabled(False)
        self.btn_update_excel.setEnabled(False)
        self.btn_open_pdf.setEnabled(False)
        self.btn_open_cad.setEnabled(False)
        self.btn_update_pdf_nums.setEnabled(False)
        self.btn_print_selected.setEnabled(False)
        self.btn_print_all.setEnabled(False)
        self.btn_open_project.setEnabled(True)
        self.btn_extract_files.setEnabled(True)
        self.btn_create_packing.setEnabled(True)
        self.btn_open_step.setEnabled(False)
        self.load_excel_files()
        self.load_pdf_files()
        self.load_steps_files()

    def open_excel_double_click(self, item):
        if not self.current_project: return
        full_path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings", item.text())
        try:
            if os.path.exists(full_path): os.startfile(full_path)
        except Exception as e: QMessageBox.critical(self, "Error", f"Error: {e}")

    def wildcard_filter(self, text, items):
        if not text: return items
        pattern = text.replace("*", ".*").replace("?", ".")
        try:
            regex = re.compile(pattern, re.IGNORECASE)
            return [i for i in items if regex.search(i)]
        except: return []

    def filter_projects(self):
        filtered = self.wildcard_filter(self.project_search.text(), self.all_projects)
        self.update_list(self.project_list, filtered)

    def filter_pdfs(self):
        filtered = self.wildcard_filter(self.pdf_search.text(), self.all_pdfs)
        self.update_list(self.pdf_list, filtered)

    def update_list(self, list_widget, items):
        list_widget.clear()
        list_widget.addItems(items)

    def load_projects(self):
        self.all_projects = main.get_all_projects(main.PROJECTS_PATH)
        self.update_list(self.project_list, self.all_projects)
        self.log("✅ Project list refreshed.")

    def load_excel_files(self):
        path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings")
        if os.path.exists(path):
            files = [f for f in os.listdir(path) if f.endswith(".xlsx") and not f.startswith("~$")]
            if files:
                self.excel_list.addItems(files)
                self.btn_open_excel.setEnabled(True)
                self.btn_update_excel.setEnabled(True)

    def load_pdf_files(self):
        path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings")
        if os.path.exists(path):
            self.all_pdfs = [f for f in os.listdir(path) if f.lower().endswith('.pdf')]
            if self.all_pdfs:
                self.update_list(self.pdf_list, self.all_pdfs)
                self.btn_open_pdf.setEnabled(True)
                self.btn_open_cad.setEnabled(True)
                self.btn_update_pdf_nums.setEnabled(True)
                self.btn_print_selected.setEnabled(True)
                self.btn_print_all.setEnabled(True)
                return
        self.all_pdfs = [] 
        self.update_list(self.pdf_list, [])
        self.btn_open_pdf.setEnabled(False)
        self.btn_open_cad.setEnabled(False)
        self.btn_update_pdf_nums.setDisabled(True)
        self.btn_print_selected.setEnabled(False)
        self.btn_print_all.setDisabled(True)

    def log(self, message):
        self.log_console.append(f"[{time.strftime('%H:%M:%S')}] {message}")
        self.log_console.ensureCursorVisible()

    def open_excel(self):
        item = self.excel_list.currentItem()
        if item: self.open_excel_double_click(item)

    def open_pdf(self):
        selected = self.pdf_list.selectedItems()
        if selected: os.startfile(os.path.join(main.PROJECTS_PATH, self.current_project, "drawings", selected[0].text()))

    def open_cad_file(self):
        selected = self.pdf_list.selectedItems()
        if not selected: return
        pdf_name = selected[0].text()
        drawing_id = pdf_name.split('_')[0]
        search_folders = [os.path.join(main.PROJECTS_PATH, self.current_project, "drawings"), main.DXF_PATH]
        found_file = None
        for folder in search_folders:
            if not folder or not os.path.exists(folder): continue
            try:
                for f in os.listdir(folder):
                    if f.lower().endswith(('.dwg', '.dxf')) and f.startswith(drawing_id):
                        found_file = os.path.join(folder, f)
                        break 
            except Exception: pass
            if found_file: break
        if found_file: os.startfile(found_file)

    def run_update_excel(self):
        self.log("Starting Excel Update Process...")
        self.worker = ProjectWorker("UPDATE_EXCEL", self.current_project)
        self.worker.log_signal.connect(self.log)
        self.worker.finished_signal.connect(self.on_worker_finished)
        self.worker.start()

    def run_update_pdf_nums(self):
        self.log("Adding project numbers to PDFs...")
        self.worker = ProjectWorker("UPDATE_PDF_NUMBERS", self.current_project)
        self.worker.log_signal.connect(self.log)
        self.worker.finished_signal.connect(self.on_worker_finished)
        self.worker.start()

    def print_selected_pdfs(self):
        bat_script_path = r"D:\technogroup\DEDECO\standards\batch_scripts\print_single_pdf.bat" 
        selected = self.pdf_list.selectedItems()
        if not selected: return
        for item in selected:
            pdf_path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings", item.text())
            subprocess.run(["cmd", "/c", bat_script_path, os.path.normpath(pdf_path)], capture_output=True, text=True, check=False)
            self.log(f"✅ Sent: {item.text()}")

    def print_all_pdfs(self):
        bat_script_path = r"D:\technogroup\DEDECO\standards\batch_scripts\print_all_pdfs.bat" 
        drawings_folder = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings")
        subprocess.run(["cmd", "/c", bat_script_path, os.path.normpath(drawings_folder)], capture_output=True, text=True, check=False)
        self.log(f"✅ All PDFs sent to printer.")

    def on_worker_finished(self, msg):
        self.log(f"🏁 {msg}")
        if isinstance(msg, str):
            if "Excel processed" in msg:
                msg_box = QMessageBox(self)
                msg_box.setWindowTitle("Excel Update Complete")
                msg_box.setText(msg)
                msg_box.setIcon(QMessageBox.Information)
                open_excel_btn = msg_box.addButton("Open Updated Excel", QMessageBox.ActionRole)
                msg_box.addButton(QMessageBox.Ok)
                msg_box.exec_()
                if msg_box.clickedButton() == open_excel_btn:
                    prepared_path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings", f"00000_{self.current_project}_prepared.xlsx")
                    if os.path.exists(prepared_path): os.startfile(prepared_path)
            else:
                QMessageBox.information(self, "Status", msg)

    def load_steps_files(self):
        path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings")
        if os.path.exists(path):
            files = [f for f in os.listdir(path) if f.lower().endswith(('.step', '.stp'))]
            if files:
                self.update_list(self.steps_list, sorted(files))
                self.btn_open_step.setEnabled(True)
                return
        self.update_list(self.steps_list, [])
        self.btn_open_step.setDisabled(True)

    def open_step_file(self):
        selected = self.steps_list.currentItem()
        if selected:
            full_path = os.path.join(main.PROJECTS_PATH, self.current_project, "draw_folder", selected.text()) # Fix folder if needed
            full_path = os.path.join(main.PROJECTS_PATH, self.current_project, "drawings", selected.text())
            try: os.startfile(full_path)
            except Exception as e: QMessageBox.critical(self, "Error", f"Error: {e}")

    def open_project_folder_from_item(self, item):
        project_name = item.text()
        self.current_project = project_name
        path = os.path.join(main.PROJECTS_PATH, project_name)
        if os.path.exists(path): os.startfile(path)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = ProjectManager()
    window.show()
    sys.exit(app.exec_())
