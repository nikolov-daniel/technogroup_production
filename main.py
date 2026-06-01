import os
import json
import re
import time
import shutil
import pdfplumber
from pypdf import PdfReader
import pytesseract
from PIL import Image
from pdf2image import convert_from_path
import ocrmypdf
import fitz  # PyMuPDF
import stat
import camelot
import pandas as pd
from dotenv import load_dotenv
import zipfile # Додај го овој импорт најгоре во main.py
from datetime import date
from docx import Document
from docx2pdf import convert
from pdf2docx import Converter

load_dotenv()

# Глобални патеки
PROJECTS_PATH = os.getenv("PROJECTS_PATH")
DATABASE_PATH = os.getenv("DATABASE_PATH")
PROJECTS_JSON_PATH = os.getenv("PROJECTS_JSON_PATH")
PDFS_PATH = os.getenv("PDFS_PATH")
EXCELS_PATH = os.getenv("EXCELS_PATH")
DXF_PATH = os.getenv("DXF_PATH")
SEARCH_PATH = os.getenv("SEARCH_PATH")
SEARCH_PATH_JSON = os.getenv("SEARCH_PATH_JSON")
SEARCH_PATH_PDF = os.getenv("SEARCH_PATH_PDF")
SEARCH_PATH_PDF_JSON = os.getenv("SEARCH_PATH_PDF_JSON")

list_of_foldernames = ("drawings", "order", "packing_list", "pristignato")

# --- ТВОИ ФУНКЦИИ (БЕЗ ПРОМЕНА НА ЛОГИКАТА) ---

def create_folders_in_project(PROJECTS_PATH, project):
    for foldername in list_of_foldernames:
        folder_path = os.path.join(PROJECTS_PATH, project, foldername)
        if not os.path.exists(folder_path):
            os.makedirs(folder_path)

def get_all_projects(PROJECTS_PATH):
    foldernames = []
    for folder in os.listdir(PROJECTS_PATH):
        if os.path.isdir(os.path.join(PROJECTS_PATH, folder)):
            foldernames.append(folder)
    return foldernames

def get_all_pdf_filenames(projects_path, project):
    drawings_path = os.path.join(projects_path, project, "drawings")
    pdf_filenames_dict = {}
    pdf_filenames_list = []
    if not os.path.exists(drawings_path):
        os.makedirs(drawings_path)
        return pdf_filenames_dict, pdf_filenames_list

    for filename in os.listdir(drawings_path):
        # ПОПРАВКА: .lower() пред .endswith() за да ги најде .pdf, .PDF, .Pdf итн.
        if filename.lower().endswith('.pdf'):
            filename_lower = filename.lower()
            name = filename_lower.replace('.pdf', '').replace('.PDF', '')
            
            match = re.match(r'^([^_]+)_([^_]+)_(.+)$', name)
            if match:
                number, version, modelnumber = match.groups()
                pdf_filenames_dict.setdefault(number, []).append({
                    "version": version,
                    "modelnumber": modelnumber,
                    "filename": filename # Го чуваме оригиналното име со големи букви
                })
    
    for key, value in pdf_filenames_dict.items():
        if len(value) > 1:
            try:
                max_version = max(float(v["version"]) for v in value)
                pdf_filenames_dict[key] = [v for v in value if float(v["version"]) == max_version]
                pdf_filenames_list.append(value[0]["filename"])
            except:
                pdf_filenames_list.append(value[0]["filename"])
        else:
            pdf_filenames_list.append(value[0]["filename"])
            
    return pdf_filenames_dict, pdf_filenames_list

def search_words_for_excel_file(search_path_json, category):
    with open(search_path_json, 'r', encoding="utf-8") as f:
        content = json.load(f)
    return content.get(category, [])

def get_keywords_from_txt_files(search_path_pdf):
    all_keywords = []
    for file in os.listdir(search_path_pdf):
        if file.endswith(".txt"):
            file_path = os.path.join(search_path_pdf, file)
            with open(file_path, 'r', encoding='utf-8') as f:
                lines = [line.strip().lower() for line in f if line.strip()]
                all_keywords.extend(lines) 
    return all_keywords

import re

def update_excel_file(PROJECTS_PATH, project, zinc_numbers):
    excel_folder_path = os.path.join(PROJECTS_PATH, project, "drawings")
    
    # 1. Вчитување на категориите од .txt фајловите и JSON-от
    categories = [os.path.splitext(f)[0] for f in os.listdir(SEARCH_PATH) if f.endswith(".txt")]
    data_lists = {c: search_words_for_excel_file(SEARCH_PATH_JSON, c) for c in categories}

    excel_files = []
    for excel_file in os.listdir(excel_folder_path):
        if excel_file.endswith(".xlsx") and not excel_file.endswith("_prepared.xlsx") and not excel_file.startswith("~$"):
            excel_files.append(excel_file)

    for excel_file in excel_files:
        full_path = os.path.join(excel_folder_path, excel_file)
        
        # Читање на Excel како стринг
        df = pd.read_excel(full_path, dtype=str)
        
        # --- КОНВЕРЗИЈА НА КОЛОНИ ---
        string_cols_indices = [1, 2, 3, 5, 6]
        for idx in string_cols_indices:
            if idx < len(df.columns):
                col_name = df.columns[idx]
                df[col_name] = df.iloc[:, idx].astype(str).replace('nan', '').fillna('')

        float_cols_indices = [4, 8, 9, 10, 14, 15, 16]
        for idx in float_cols_indices:
            if idx < len(df.columns):
                col_name = df.columns[idx]
                df[col_name] = pd.to_numeric(df.iloc[:, idx], errors='coerce').fillna(0.0)

        # --- ПРЕБАРУВАЊЕ ЗА ФЛЕКСИБНИ ТОЧНИ ФРАЗИ (Колона D) ---
        if len(df.columns) > 3:
            col_d_name = df.columns[3]  # Колона D
            
            # Внатрешна функција за флексибилно пребарување (од претходниот чекор)
            def check_flexible_match(text):
                if not text: return False
                text_str = str(text).lower()
                for phrase in keywords:
                    phrase_words = phrase.lower().split()
                    match_all = True
                    for word in phrase_words:
                        pattern = rf'\b{re.escape(word)}\b'
                        if not re.search(pattern, text_str):
                            match_all = False
                            break
                    if match_all: return True
                return False

            for category, keywords in data_lists.items():
                # Ја користиме функцијата за секоја категорија
                # Важно: мораме локално да ја дефинираме или да ја пренесеме надвор
                # Тука ја користиме со помош на lambda за да ги пратиме keywords
                df[category] = df[col_d_name].apply(
                    lambda x: (lambda kw: (
                        # Ова е краток начин за пребарување во lambda:
                        any(all(re.search(rf'\b{re.escape(w)}\b', str(x).lower()) 
                            for w in p.lower().split()) for p in kw)
                    ))(keywords)
                )

        # --- PDF ВРЗКА (Drawings & Zinc) ---
        get_fielnames = get_all_pdf_filenames(PROJECTS_PATH, project)
        numbers_keys = list(get_fielnames[0].keys())
        
        id_col = df.columns[2] # Колона C
        df["drawings"] = df[id_col].isin(numbers_keys)
        df["zinc"] = df[id_col].isin(zinc_numbers)
        
        data_drawings = df[df["drawings"] == True].copy()

        if not data_drawings.empty:
            val_col = df.columns[4] # Колона E
            data_drawings = (
                data_drawings.groupby(id_col)[val_col]
                .sum()
                .reset_index()
                .sort_values(by=id_col, ascending=True)
            )

        # --- ЗАЧУВУВАЊЕ СО ПОСЕБНИ SHEETS ---
        excel_file_output = os.path.join(excel_folder_path, f"00000_{project}_prepared.xlsx")
        
        while True:
            try:
                shutil.copy(full_path, excel_file_output)
                break
            except:
                time.sleep(5)

        with pd.ExcelWriter(excel_file_output, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            # 1. Главниот sheet со сите модификации
            df.to_excel(writer, sheet_name="excel_modified", index=False)
            
            # 2. Креирање посебен sheet за секоја категорија
            for category in categories:
                # Земаме само редовите каде што категоријата е True
                category_df = df[df[category] == True].copy()
                
                if not category_df.empty:
                    # Се зачувуваат сите оригинални колони + колоната за таа категорија
                    # (Excel sheet names cannot exceed 31 characters)
                    sheet_name = category[:31] 
                    category_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # 3. Sheet за цртежи
            if not data_drawings.empty:
                data_drawings.to_excel(writer, sheet_name="crtezi", index=False)
        
        qty_map = data_drawings.set_index(data_drawings.columns[0])[data_drawings.columns[1]].to_dict()
        return qty_map


def search_through_pdf(pdf_filenames_list, PROJECTS_PATH, project, pdf_search_keywords):
    drawings_path = os.path.join(PROJECTS_PATH, project, "drawings")
    keywords_lower = [k.lower() for k in pdf_search_keywords] 
    pdf_containing, pdf_not, ocr_required = [], [], []

    for pdf in pdf_filenames_list:
        pdf_path = os.path.join(drawings_path, pdf)
        full_text = ""
        try:
            doc = fitz.open(pdf_path)
            full_text = " ".join([page.get_text() or "" for page in doc])
            doc.close()

            if not full_text.strip():
                # Овде можеш да додадеш OCR ако е потребно
                pass 

            found = any(k in full_text.lower() for k in keywords_lower)
            if found: 
                pdf_containing.append(pdf)
            else: 
                pdf_not.append(pdf)
        except Exception as e:
            print(f"Error: {e}")
            
    # Ова е делот за ЦИНК: Ги земаме само првите цифри од името на фајлот
    zinc_numbers = list(set(f.split('_')[0] for f in pdf_containing))
    return pdf_containing, pdf_not, ocr_required, zinc_numbers

def add_project_number_to_pdf(pdf_path, project_number, quantity_map):
    try:
        with fitz.open(pdf_path) as doc:
            page = doc[0] 
            rect = page.rect
            width = rect.width
            height = rect.height
            
            is_a4 = (width < 650 and height < 900) or (width < 900 and height < 650)
            
            if is_a4:
                font_size = 12
                rotation = 0
                x_project = 70
                y_project = 50
                x_quantity = 70
                y_quantity = y_project + (font_size * 1.5) 
            else:
                # Сразмерно зголемување на фонтот
                if width < 1200: font_size = 18
                elif width < 1700: font_size = 24
                elif width < 2400: font_size = 30
                else: font_size = 36
                
                rotation = 90
                # ПОЗИЦИЈА: Многу поблизо до левата работна линија
                # Кога е ротирано 90 степени, X е хоризонталната позиција
                # Project Number е најлево, Quantity е десно од него (подолу во однос на ротацијата)
                x_project = 40           # Прва линија (найлево)
                x_quantity = x_project + (font_size * 1.6) # Втора линија (подесно)
                
                # Y позицијата е еднаква за двете линии (долу на страницата)
                y_project = y_quantity = height - 40 

            filename = os.path.basename(pdf_path)
            drawing_number = filename.split('_')[0]
            qty = str(quantity_map.get(drawing_number, "N/A"))
            
            text_project = f"Project Number: {project_number}"
            text_qty = f"Quantity: {qty.split('.')[0]}"
            
            if is_a4:
                existing_text = page.search_for(text_project)
                if len(existing_text) > 0:
                    return 

            font_path = "C:\\Windows\\Fonts\\arialbd.ttf" 
            f_file = font_path if os.path.exists(font_path) else None
            f_name = "arialbd" if os.path.exists(font_path) else "helv-bold"

            # Линија 1: Project Number (Најлево)
            page.insert_text(
                (x_project, y_project), 
                text_project, 
                fontsize=font_size, 
                color=(0, 0, 0), 
                fontfile=f_file, 
                fontname=f_name, 
                rotate=rotation
            )
            
            # Линија 2: Quantity (Десно од Project Number)
            page.insert_text(
                (x_quantity, y_quantity), 
                text_qty, 
                fontsize=font_size, 
                color=(0, 0, 0), 
                fontfile=f_file, 
                fontname=f_name, 
                rotate=rotation
            )

            try:
                doc.save(doc.name, incremental=True)
                return 
            except Exception as e:
                temp_path = pdf_path + ".tmp"
                doc.save(temp_path, incremental=False)
        
        os.chmod(pdf_path, stat.S_IWRITE)
        for attempt in range(3):
            try:
                os.replace(temp_path, pdf_path)
                break 
            except PermissionError:
                time.sleep(0.5)

    except Exception as e:
        print(f"❌ Critical Error processing {pdf_path}: {e}")


def create_project_folders(projects_path, project_name):
    """Креира ги сите потребни фолдери за нов проект"""
    project_dir = os.path.join(projects_path, project_name)
    folders = ["drawings", "order", "packing_list", "pristignato"]
    
    if not os.path.exists(project_dir):
        os.makedirs(project_dir)
        for folder in folders:
            os.makedirs(os.path.join(project_dir, folder))
        return True
    return False


def ensure_project_structure(projects_path, project):
    """
    Проверува дали постојат потребните фолдери.
    Ако не постојат - ги креира.
    Ако постојат со големи букви - ги преименува во мали.
    """
    required_folders = ["drawings", "order", "packing_list", "pristignato"]
    project_dir = os.path.join(projects_path, project)
    
    if not os.path.exists(project_dir):
        os.makedirs(project_dir)

    # 1. ПРОВЕРКА И ПРЕИМЕНУВАЊЕ НА ПОСТОЈНИ ФОЛДЕРИ (Lowercase)
    current_folders = os.listdir(project_dir)
    for folder in current_folders:
        folder_path = os.path.join(project_dir, folder)
        if os.path.isdir(folder_path):
            # Ако името на фолдерот во мали букви е во листата на потребни фолдери
            # но името во моментот НЕ Е во мали букви (пр. "Drawings" != "drawings")
            if folder.lower() in required_folders and folder != folder.lower():
                new_name = folder.lower()
                new_path = os.path.join(project_dir, new_name)
                try:
                    os.rename(folder_path, new_path)
                    print(f"Renamed {folder} -> {new_name}")
                except Exception as e:
                    print(f"Could not rename {folder}: {e}")

    # 2. КРЕИРАЊЕ НА ФОЛДЕРИ ШТО НЕ ПОСТОЈАТ
    for folder in required_folders:
        folder_path = os.path.join(project_dir, folder)
        if not os.path.exists(folder_path):
            os.makedirs(folder_path)
            print(f"Created missing folder: {folder}")

    return True

def extract_project_files(projects_path, project):
    ensure_project_structure(projects_path, project)
    
    pristignato_path = os.path.join(projects_path, project, "pristignato")
    drawings_path = os.path.join(projects_path, project, "drawings")
    
    # 1. Наоѓање на СИТЕ ZIP фајлови во првото ниво на 'pristignato'
    # os.listdir ги зема само фајловите во тој фолдер, не влегува во подфолдери
    zip_files = [f for f in os.listdir(pristignato_path) if f.lower().endswith('.zip')]
    
    if zip_files:
        extracted_count = 0
        errors = []
        
        for zip_file in zip_files:
            zip_full_path = os.path.join(pristignato_path, zip_file)
            try:
                with zipfile.ZipFile(zip_full_path, 'r') as zip_ref:
                    zip_ref.extractall(drawings_path)
                extracted_count += 1
                print(f"✅ Extracted: {zip_file}")
            except Exception as e:
                errors.append(f"{zip_file}: {e}")
        
        # Создај порака за корисникот
        if errors:
            error_msg = " | ".join(errors)
            success_msg = f"Extracted {extracted_count} ZIP files, but encountered errors: {error_msg}"
        else:
            success_msg = f"Successfully extracted {extracted_count} ZIP files to drawings."
            
        # Продолжи со Order фајлот
        success_order = ensure_order_file_present(projects_path, project)
        if success_order:
            return True, success_msg
        else:
            return True, f"{success_msg} (But no Order PDF was found)."
    else:
        # Ако воопшто нема ZIP фајлови, провери дали има Order фајл
        success_order = ensure_order_file_present(projects_path, project)
        if success_order:
            return True, "No ZIP files found, but Order file is present."
        else:
            return False, "No ZIP files found and no suitable Order PDF could be located."



def extract_info_from_order_pdf(projects_path, project):
    order_folder = os.path.join(projects_path, project, "order")
    if not os.path.exists(order_folder):
        return {}

    order_files = [f for f in os.listdir(order_folder) if f.lower().endswith('.pdf')]
    if not order_files:
        return {}

    order_pdf_path = os.path.join(order_folder, order_files[0])
    full_text = ""
    
    try:
        try:
            with fitz.open(order_pdf_path) as doc:
                full_text = "".join([page.get_text() or "" for page in doc])
        except Exception:
            temp_repaired = order_pdf_path + ".repaired.pdf"
            ocrmypdf.ocr(order_pdf_path, temp_repaired, language="deu+ita", force_ocr=True)
            with fitz.open(temp_repaired) as doc_rep:
                full_text = "".join([page.get_text() or "" for page in doc_rep])
            if os.path.exists(temp_repaired): os.remove(temp_repaired)

        if not full_text.strip():
            temp_ocr = order_pdf_path + ".ocr.pdf"
            ocrmypdf.ocr(order_pdf_path, temp_ocr, language="deu+ita", force_ocr=True)
            with fitz.open(temp_ocr) as doc_ocr:
                full_text = "".join([page.get_text() or "" for page in doc_ocr])
            if os.path.exists(temp_ocr): os.remove(temp_ocr)

        data = {}
        proj_match = re.search(r"Progetto:\s*([A-Z0-9/\-]+)", full_text, re.IGNORECASE)
        data["PROJECT_NUMBER"] = proj_match.group(1).strip() if proj_match else "N/A"
        
        client_match = re.search(r"Cliente:\s*(.*)", full_text, re.IGNORECASE)
        data["CLIENT_NAME"] = client_match.group(1).strip() if client_match else "N/A"

        # --- МОДИФИЦИРАНО: Додавање на "RAL " преди бројот ---
        ral1_match = re.search(r"Colore\s+macchina:.*?RAL\s*[! \s]*([0-9]+)", full_text, re.IGNORECASE)
        data["RAL_COLOR1"] = f"RAL {ral1_match.group(1).strip()}" if ral1_match else "N/A"
        
        ral2_match = re.search(r"Colore\s+pezzi\s+mobili:.*?RAL\s*[! \s]*([0-9]+)", full_text, re.IGNORECASE)
        data["RAL_COLOR2"] = f"RAL {ral2_match.group(1).strip()}" if ral2_match else "N/A"

        return data

    except Exception as e:
        print(f"❌ Error extracting info: {e}")
        return {}


def get_machine_info_from_excel(projects_path, project):
    drawings_folder = os.path.join(projects_path, project, "drawings")
    if not os.path.exists(drawings_folder):
        return "N/A", "N/A"

    excel_files = [f for f in os.listdir(drawings_folder) if f.endswith(".xlsx") 
                   and not f.endswith("_prepared.xlsx") and not f.startswith("~$")]
    
    if not excel_files:
        return "N/A", "N/A"

    original_excel = excel_files[0]
    full_path = os.path.join(drawings_folder, original_excel)
    
    try:
        m_num_match = re.match(r'^(\d+)', original_excel)
        m_number = m_num_match.group(1) if m_num_match else "N/A"
        
        df = pd.read_excel(full_path, header=None, nrows=2)
        if df.shape[0] >= 2 and df.shape[1] >= 4:
            m_name = str(df.iloc[1, 3]).strip()
        else:
            m_name = "N/A"
            
        return m_number, m_name
    except Exception as e:
        print(f"❌ Excel Error: {e}")
        return "N/A", "N/A"

def safe_replace_pdf_text(template_path, output_path, data):
    try:
        with fitz.open(template_path) as doc:
            variables_file = r"D:\technogroup\DEDECO\templates\VARIABLES.txt"
            with open(variables_file, 'r', encoding='utf-8') as f:
                needed_vars = [line.strip() for line in f if line.strip()]

            font_path = "C:\\Windows\\Fonts\\arialbd.ttf"
            
            for page in doc:
                replacements = []
                for var in needed_vars:
                    instances = page.search_for(var)
                    for rect in instances:
                        # Сними ги координатите за подоцна
                        value = str(data.get(var, "N/A"))
                        replacements.append((rect, value))
                        # Означи за бришење
                        page.add_redact_annot(rect, fill=(1, 1, 1))

                # СЕГА БРИШИ СÈ ОД ФАЈЛОТ
                page.apply_redactions()

                # СЕГА ПИШИ НОВО
                for rect, value in replacements:
                    text_position = (rect.x0, rect.y1 - 2)
                    if os.path.exists(font_path):
                        page.insert_text(text_position, value, fontsize=10, color=(0,0,0), fontfile=font_path)
                    else:
                        page.insert_text(text_position, value, fontsize=10, color=(0,0,0), fontname="helv-bold")

            # КЛУЧНО: Зачувај го со чистење на "ѓубрето" (garbage collection)
            doc.save(output_path, garbage=4, deflate=True, clean=True)
            return True
    except Exception as e:
        print(f"❌ Error: {e}")
        return False

# 2. ЛОГИКА ЗА WORD И PDF КОНВЕРЗИЈА
# =============================================================================

def replace_text_in_docx(doc_path, output_path, data):
    """Заменува сите {{PROMENLIVA}} во Word документот со вредности од речникот data"""
    doc = Document(doc_path)

    # Функција за замена во параграф
    def replace_in_paragraph(paragraph):
        for key, value in data.items():
            placeholder = f"{{{{{key}}}}}" # Ова бара {{PROJECT_NUMBER}}
            if placeholder in paragraph.text:
                paragraph.text = paragraph.text.replace(placeholder, str(value))

    # 1. Замена во сите параграфи на документот
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph)

    # 2. Замена во сите табели (многу важно за Packing List)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph)

    doc.save(output_path)

def pdf_to_word_initial(pdf_path, word_path):
    """Првоначална конверзија на PDF темплејт во Word"""
    cv = Converter(pdf_path)
    cv.convert(word_path, start=0, end=None)
    cv.close()

# =============================================================================
# 3. ГЛАВНА ФУНКЦИЈА (ПОВРЗУВАЊЕ НА С�Е)
# =============================================================================
def generate_packing_list_logic(projects_path, project):
    try:
        # --- СИГУРНОСТ: ПРВ ПОВИКАЈ ЈА ФУНКЦИЈАТА ЗА ORDER ФАЈЛОТ ---
        ensure_order_file_present(projects_path, project)

        pdf_template_path = r"D:\technogroup\DEDECO\templates\ORDER_NUMBER_Packing list_TechnoGroup.pdf"
        word_template_path = r"D:\technogroup\DEDECO\templates\template.docx" 
        output_folder = os.path.join(projects_path, project, "packing_list")
        
        if not os.path.exists(output_folder):
            os.makedirs(output_folder)

        # --- ГЕНЕРИРАЊЕ НА ДАТУМ ЗА ИМЕТО НА ФАЈЛОТ (YYYYMMDD) ---
        date_prefix = date.today().strftime("%Y%m%d") # Пр. 20231027
            
        temp_word_path = os.path.join(output_folder, f"temp_{project}.docx")
        
        # ПОПРАВКА: Додавање на датумот како префикс во името на PDF-от
        final_pdf_name = f"{date_prefix}_Packing_List_{project}.pdf"
        final_pdf_path = os.path.join(output_folder, final_pdf_name)

        if not os.path.exists(word_template_path):
            pdf_to_word_initial(pdf_template_path, word_template_path)
            return "Word template created! Please add {{VARIABLES}} and run again."

        # Собирање податоци
        extracted_data = extract_info_from_order_pdf(projects_path, project)
        m_number, m_name = get_machine_info_from_excel(projects_path, project)
        
        final_data = extracted_data.copy()
        final_data.update({
            "MACHINE_NUMBER": m_number,
            "MACHINE_NAME": m_name,
            "DATE_TRANSPORT": date.today().strftime("%d.%m.%Y"),
            "ORDER_NUMBER": project
        })

        # Замена во Word и конверзија во PDF
        replace_text_in_docx(word_template_path, temp_word_path, final_data)
        convert(temp_word_path, final_pdf_path)
        
        if os.path.exists(temp_word_path):
            os.remove(temp_word_path)

        print(f"✅ Successfully generated: {final_pdf_name}")
        return True

    except Exception as e:
        print(f"❌ Critical Error in Pipeline: {e}")
        return False


def ensure_order_file_present(projects_path, project):
    """
    Проверува дали постои Order PDF во фолдерот 'order'.
    Ако не, го пребарува во 'pristignato' и 'drawings' и го копира.
    """
    order_path = os.path.join(projects_path, project, "order")
    
    # 1. ПРОВЕРКА: Дали веќе има PDF во order фолдерот?
    if os.path.exists(order_path):
        existing_pdfs = [f for f in os.listdir(order_path) if f.lower().endswith(".pdf")]
        if existing_pdfs:
            return True # Веќе имаме фајл, нема потреба од копирање

    print(f"🔍 Order file missing for {project}. Searching in other folders...")
    
    pristignato_path = os.path.join(projects_path, project, "pristignato")
    drawings_path = os.path.join(projects_path, project, "drawings")
    project_lower = project.lower().strip()
    
    # Листа на места за пребарување
    search_locations = [pristignato_path, drawings_path]
    candidates = []

    for location in search_locations:
        if not os.path.exists(location): continue
        for root, dirs, files in os.walk(location):
            for f in files:
                if f.lower().endswith(".pdf"):
                    f_lower = f.lower()
                    # ПРИОРИТЕТИЗАЦИЈА:
                    # Приоритет 1: Содржи 'ord' И име на проект (Најсигурно)
                    if "ord" in f_lower and project_lower in f_lower:
                        candidates.append((src := os.path.join(root, f), 3))
                    # Приоритет 2: Содржи само 'ord'
                    elif "ord" in f_lower:
                        candidates.append((src := os.path.join(root, f), 2))
                    # Приоритет 3: Содржи само име на проект
                    elif project_lower in f_lower:
                        # Исклучуваме фајлови што изгледаат како цртежи (пр. имаат _00_V)
                        if "_0" not in f_lower and "v0" not in f_lower:
                            candidates.append((src := os.path.join(root, f), 1))

    if not candidates:
        print(f"❌ No suitable order file found for project {project}")
        return False

    # Земи го најдобриот кандидат (со највисок приоритет)
    candidates.sort(key=lambda x: x[1], reverse=True)
    best_file_path, priority = candidates[0]
    filename = os.path.basename(best_file_path)
    
    try:
        dst = os.path.join(order_path, filename)
        shutil.copy2(best_file_path, dst)
        print(f"✅ Order file recovered and copied: {filename} (Priority {priority})")
        return True
    except Exception as e:
        print(f"❌ Error copying order file: {e}")
        return False
