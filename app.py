import io
import math
import hashlib
import re
import traceback
from collections import defaultdict

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# -------------------- НАСТРОЙКИ --------------------
st.set_page_config(page_title="Сборка бюджета", page_icon="📊", layout="wide")

st.title("📊 Сборка бюджета")
st.caption("Загрузка исходников (Excel + XML) → проверка → сборка единого Excel.")
st.info("Файл формируется даже при наличии ошибок. Проблемы попадают на вкладку «Журнал ошибок».")

uploaded_files = st.file_uploader(
    "Загрузите Excel-файлы проектов и XML-файлы (или оба сразу)",
    type=["xlsx", "xml"],
    accept_multiple_files=True,
    help="Для Excel: листы «Титульная», «Команда», «Закупки».\nДля XML: Project_ID, Type, Name, Leader, Sites, Publications, RID."
)

selected_count = len(uploaded_files) if uploaded_files else 0
if selected_count:
    st.success(f"Выбрано файлов: {selected_count}")
else:
    st.warning("Сначала выберите файлы .xlsx или .xml.")

TITLE_SHEET = "Титульная"
TEAM_SHEET = "Команда"
PURCHASE_SHEET = "Закупки"

TITLE_LABELS = ["Идентификатор проекта", "Тип проекта", "Название проекта", "Руководитель", "Площадки", "Публикаций в 2027 году", "РИД в 2027 году"]

TEAM_HEADERS = ["Сотрудник", "Роль", "Доля ставки", "Рабочих дней в месяце", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "Трудозатраты, месяцы", "Доля рабочего времени на проекте", "Project_ID", "Filename", "Тип проекта", "Название проекта", "Тип записи"]

PURCHASE_HEADERS = ["ОЦДИ", "Категория закупок", "Исполнители внутренних услуг", "Что закупаем", "Цена", "Количество", "Сумма, руб.", "Дата поставки", "ФЛС", "Потрачено", "ZAKUP", "Комментарий", "Project_ID", "Filename", "Тип проекта", "Название проекта", "Project NameID"]

TITLE_HEADERS = ["Идентификатор проекта", "Тип проекта", "Название проекта", "Руководитель", "Площадки", "Публикаций в 2027 году", "РИД в 2027 году", "Бюджет на закупки", "Потрачено", "ФОТ", "Внутренние услуги", "Магазинчик", "Оборудование", "Расходники", "Услуги", "Публикации", "Командировки", "Оборудование (ОЦДИ)", "Filename"]

LOG_HEADERS = ["Уровень", "Filename", "Project_ID", "Лист", "Строка / ячейка", "Сотрудник или закупка", "Проверка", "Описание проблемы", "Исходное значение", "Что удалось рассчитать", "Рекомендация"]

KNOWN_CATEGORIES = {"Расходники", "Оборудование", "Магазинчик", "Услуги", "Внутренние услуги", "Командировки", "Публикации"}


# -------------------- ОБЩИЕ ФУНКЦИИ --------------------
def clean(value):
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        return value if value else None
    return value

def to_number(value):
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(value) else None
    if isinstance(value, str):
        text = value.strip().replace(" ", "").replace(",", ".")
        try:
            result = float(text)
            return result if math.isfinite(result) else None
        except ValueError:
            return None
    return None

def add_issue(logs, level, filename, project_id, sheet, cell, subject, check, description, original=None, calculated=None, recommendation="Проверить исходный файл."):
    logs.append([level, filename, project_id, sheet, cell, subject, check, description, original, calculated, recommendation])

def normalize_record(value):
    if value is None:
        return ""
    text = str(value).replace("ё", "е").casefold()
    return re.sub(r"\s+", " ", text).strip()

# ... (весь ваш код классификации, looks_like_person_name и т.д. остаётся без изменений) ...

# -------------------- ЧТЕНИЕ ИСХОДНОГО ФАЙЛА --------------------
def read_project(upload, logs):
    filename = upload.name
    file_bytes = upload.getvalue()

    # === XML ===
    if filename.lower().endswith('.xml'):
        try:
            import xmltodict
            xml_dict = xmltodict.parse(file_bytes)
        except Exception as exc:
            add_issue(logs, "Ошибка", filename, None, "-", "-", "Открытие XML", "Не удалось разобрать XML.", repr(exc), None, "Проверьте корректность файла.")
            return None

        try:
            project_id = clean(xml_dict.get("Project", {}).get("Project_ID") or "")
            project_type = clean(xml_dict.get("Project", {}).get("Type"))
            project_name = clean(xml_dict.get("Project", {}).get("Name"))
            leader = clean(xml_dict.get("Project", {}).get("Leader"))
            sites = clean(xml_dict.get("Project", {}).get("Sites"))
            publications = clean(xml_dict.get("Project", {}).get("Publications"))
            rid = clean(xml_dict.get("Project", {}).get("RID"))
        except Exception as exc:
            add_issue(logs, "Ошибка", filename, None, "-", "-", "Разбор XML", "Не удалось извлечь данные из XML.", None, None, "Проверьте структуру файла.")
            return None

        if not all([project_id, project_type, project_name]):
            add_issue(logs, "Ошибка", filename, None, "-", "-", "Обязательные поля", "В XML отсутствует Project_ID, Тип или Название.", None, None, "XML должен содержать хотя бы эти три поля.")
            return None

        title_values = [project_id, project_type, project_name, leader, sites, publications, rid]
        project = {
            "filename": filename,
            "project_id": project_id,
            "project_type": project_type,
            "project_name": project_name,
            "title": title_values,
            "team": [],
            "purchases": [],
        }
        return project

    # === EXCEL ===
    try:
        workbook = load_workbook(io.BytesIO(file_bytes), data_only=True)  # data_only=True — читаем значения, а не формулы
    except Exception as exc:
        add_issue(logs, "Ошибка", filename, None, "-", "-", "Открытие файла", "Не удалось прочитать Excel-файл.", repr(exc), None, "Пересохраните исходник в формате .xlsx и загрузите повторно.")
        return None

    required_sheets = [TITLE_SHEET, TEAM_SHEET, PURCHASE_SHEET]
    missing = [name for name in required_sheets if name not in workbook.sheetnames]
    for name in missing:
        add_issue(logs, "Ошибка", filename, None, name, "-", "Обязательный лист", "В книге отсутствует обязательный лист.", name, None)
    if missing:
        return None

    title_ws = workbook[TITLE_SHEET]
    title_values = [clean(title_ws.cell(row, 2).value) for row in range(1, 8)]
    project_id = title_values[0]

    # ... (весь ваш код чтения Команды и Закупок остаётся без изменений до конца функции) ...

    return project


# -------------------- ФОРМИРОВАНИЕ ИТОГОВОГО EXCEL --------------------
# (ваш существующий build_output остаётся без изменений)

# -------------------- ИНТЕРФЕЙС --------------------
# (ваш существующий интерфейс остаётся без изменений)

current_upload_signature = tuple(
    (uploaded.name, hashlib.md5(uploaded.getvalue()).hexdigest())
    for uploaded in (uploaded_files or [])
)
if st.session_state.get("upload_signature") != current_upload_signature:
    st.session_state.projects_for_build = None
    st.session_state.classification_map = {}
    st.session_state.classification_counts = {}
    st.session_state.analysis_logs = []
    st.session_state.upload_signature = current_upload_signature

if "projects_for_build" not in st.session_state:
    st.session_state.projects_for_build = None
if "classification_map" not in st.session_state:
    st.session_state.classification_map = {}
if "classification_counts" not in st.session_state:
    st.session_state.classification_counts = {}
if "classification_review" not in st.session_state:
    st.session_state.classification_review = {}
if "analysis_logs" not in st.session_state:
    st.session_state.analysis_logs = []

if uploaded_files:
    if st.button("🔎 Проанализировать записи команды", type="primary", use_container_width=True):
        issues = []
        projects = []
        progress = st.progress(0)
        status = st.empty()
        for index, uploaded in enumerate(uploaded_files, start=1):
            status.write(f"Анализируется {uploaded.name} ({index}/{len(uploaded_files)})")
            try:
                project = read_project(uploaded, issues)
                if project is not None:
                    projects.append(project)
            except Exception as exc:
                add_issue(issues, "Ошибка", uploaded.name, None, "Обработка файла", "-", "Непредвиденная ошибка", repr(exc), traceback.format_exc(), None, "Файл пропущен.")
            progress.progress(index / len(uploaded_files))
        st.session_state.projects_for_build = projects
        st.session_state.analysis_logs = issues

        # ... (ваш код классификации остаётся без изменений) ...

        st.rerun()

if st.session_state.projects_for_build is not None:
    # ... (ваш код подтверждения сборки и build_output остаётся без изменений) ...
