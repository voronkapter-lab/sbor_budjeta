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
st.caption("Загрузка исходников → проверка → сборка единого Excel.")
st.info(
    "Файл формируется даже при наличии ошибок. Проблемы и предупреждения "
    "попадут на отдельную вкладку «Журнал ошибок»."
)

# Загрузчик показывается сразу, до объявления обработчиков.
uploaded_files = st.file_uploader(
    "Загрузите Excel-файлы проектов",
    type=["xlsx"],
    accept_multiple_files=True,
    help="В каждом файле должны быть листы «Титульная», «Команда» и «Закупки»."
)

selected_count = len(uploaded_files) if uploaded_files else 0
if selected_count:
    st.success(f"Выбрано файлов: {selected_count}")
else:
    st.warning("Сначала выберите один или несколько файлов .xlsx.")

TITLE_SHEET = "Титульная"
TEAM_SHEET = "Команда"
PURCHASE_SHEET = "Закупки"

TITLE_LABELS = [
    "Идентификатор проекта",
    "Тип проекта",
    "Название проекта",
    "Руководитель",
    "Площадки",
    "Публикаций в 2027 году",
    "РИД в 2027 году",
]

TEAM_HEADERS = [
    "Сотрудник", "Роль", "Доля ставки", "Рабочих дней в месяце",
    "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12",
    "Трудозатраты, месяцы", "Доля рабочего времени на проекте",
    "Project_ID", "Filename", "Тип проекта", "Название проекта", "Тип записи",
]

PURCHASE_HEADERS = [
    "ОЦДИ", "Категория закупок", "Исполнители внутренних услуг",
    "Что закупаем", "Цена", "Количество", "Сумма, руб.",
    "Дата поставки", "ФЛС", "Потрачено", "ZAKUP", "Комментарий",
    "Project_ID", "Filename", "Тип проекта", "Название проекта",
    "Project NameID",
]

TITLE_HEADERS = [
    "Идентификатор проекта", "Тип проекта", "Название проекта", "Руководитель",
    "Площадки", "Публикаций в 2027 году", "РИД в 2027 году",
    "Бюджет на закупки", "Потрачено", "ФОТ", "Внутренние услуги",
    "Магазинчик", "Оборудование", "Расходники", "Услуги",
    "Публикации", "Командировки", "Оборудование (ОЦДИ)", "Filename",
]

LOG_HEADERS = [
    "Уровень", "Filename", "Project_ID", "Лист", "Строка / ячейка",
    "Сотрудник или закупка", "Проверка", "Описание проблемы",
    "Исходное значение", "Что удалось рассчитать", "Рекомендация",
]

KNOWN_CATEGORIES = {
    "Расходники", "Оборудование", "Магазинчик", "Услуги",
    "Внутренние услуги", "Командировки", "Публикации",
}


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


def add_issue(logs, level, filename, project_id, sheet, cell, subject,
              check, description, original=None, calculated=None,
              recommendation="Проверить исходный файл."):
    logs.append([
        level, filename, project_id, sheet, cell, subject, check,
        description, original, calculated, recommendation
    ])


def normalize_record(value):
    """Нормализация текстового значения для сопоставления строк и ручной классификации."""
    if value is None:
        return ""
    text = str(value).replace("ё", "е").casefold()
    return re.sub(r"\s+", " ", text).strip()


# Явные маркеры вакансии имеют наивысший приоритет.
EXPLICIT_VACANCY_MARKERS = {
    "вакансия", "вакансии", "вакантно", "вакантная", "вакантный",
    "требуется", "требуются", "подбор", "незанятая", "незанятый",
}

# Названия должностей и статусов: сами по себе или в сочетании с номером/уточнением
# относятся к вакансии, но не должны превращать обычное ФИО в вакансию.
ROLE_MARKERS = {
    "студент", "студенты", "стажер", "стажерка", "практикант",
    "сотрудник", "сотрудники", "лаборант", "лаборанты", "техник",
    "инженер", "ассистент", "специалист", "руководитель", "менеджер",
    "должность", "уборщик", "оператор", "координатор", "администратор",
    "исследователь", "аналитик", "эксперт", "консультант", "программист",
    "разработчик", "младший", "старший",
}

NAME_WORD_RE = re.compile(r"^[А-Яа-яЁёA-Za-z]+(?:[-'][А-Яа-яЁёA-Za-z]+)*$")
INITIAL_RE = re.compile(r"^(?:[А-Яа-яЁёA-Za-z]\.?){1,3}$")

def looks_like_person_name(value):
    """Распознаёт распространённые ФИО: 2–3 слова, фамилия с инициалами."""
    if not isinstance(value, str):
        return False
    text = re.sub(r"\s+", " ", value.strip())
    if not text or re.search(r"[()\[\]{}0-9*/]", text):
        return False
    words = text.split()
    if len(words) not in (2, 3):
        return False
    normalized_words = [w.strip(".,;:").casefold().replace("ё", "е") for w in words]
    if any(w in EXPLICIT_VACANCY_MARKERS or w in ROLE_MARKERS for w in normalized_words):
        return False
    # Допускаем Иванов Иван, Иванов Иван Иванович, Иванов И.И., Иванов И.
    valid_tokens = [bool(NAME_WORD_RE.fullmatch(w) or INITIAL_RE.fullmatch(w)) for w in words]
    if not all(valid_tokens):
        return False
    # Не считаем сочетание двух одиночных инициалов полноценной записью ФИО.
    if all(INITIAL_RE.fullmatch(w) for w in words):
        return False
    return True

def suggest_record_type(value):
    """Классифицирует запись: явная вакансия → должность → ФИО → вакансия."""
    normalized = normalize_record(value)
    if not normalized:
        return "Вакансия"
    words = re.findall(r"[а-яёa-z]+", normalized)
    if any(word in EXPLICIT_VACANCY_MARKERS for word in words):
        return "Вакансия"
    if looks_like_person_name(str(value)):
        return "Сотрудник"
    if any(word in ROLE_MARKERS for word in words):
        return "Вакансия"
    return "Вакансия"


def has_user_data(values):
    for value in values:
        if isinstance(value, str) and value.startswith("="):
            continue
        if clean(value) is not None:
            return True
    return False


# -------------------- ЧТЕНИЕ ИСХОДНОГО ФАЙЛА --------------------
def read_project(upload, logs):
    filename = upload.name
    file_bytes = upload.getvalue()

    try:
        # Формулы читаем как формулы: D/Q/R и G пересчитываем сами.
        workbook = load_workbook(io.BytesIO(file_bytes), data_only=False, read_only=False)
    except Exception as exc:
        add_issue(logs, "Ошибка", filename, None, "-", "-", "Открытие файла",
                  "Не удалось прочитать Excel-файл.", repr(exc), None,
                  "Пересохранить исходник в формате .xlsx и загрузить повторно.")
        return None

    required_sheets = [TITLE_SHEET, TEAM_SHEET, PURCHASE_SHEET]
    missing = [name for name in required_sheets if name not in workbook.sheetnames]
    for name in missing:
        add_issue(logs, "Ошибка", filename, None, name, "-", "Обязательный лист",
                  "В книге отсутствует обязательный лист.", name, None)
    if missing:
        return None

    # Титульная: используем только значения B1:B7. Названия строк A1:A7
    # проверяем, но не используем как источник значений.
    title_ws = workbook[TITLE_SHEET]
    title_values = [clean(title_ws.cell(row, 2).value) for row in range(1, 8)]
    project_id = title_values[0]
    for row_num, value in enumerate(title_values, start=1):
        expected = TITLE_LABELS[row_num - 1]
        actual = clean(title_ws.cell(row_num, 1).value)
        if actual != expected:
            actual_text = "пусто" if actual is None else str(actual)
            description = (
                f"В A{row_num} ожидалось «{expected}», найдено «{actual_text}». "
                f"Значение перенесено по позиции из B{row_num}."
            )
            add_issue(logs, "Предупреждение", filename, project_id, TITLE_SHEET,
                      f"A{row_num}", "Название показателя", description,
                      actual, value, "Проверить, не изменился ли смысл строки.")
        if value is None:
            level = "Ошибка" if row_num in (1, 3) else "Предупреждение"
            add_issue(logs, level, filename, project_id, TITLE_SHEET,
                      f"B{row_num}", "Пустое значение шапки",
                      f"Не заполнено значение «{expected}».", None, None,
                      "Проверить и при необходимости заполнить исходную шапку.")

    project = {
        "filename": filename,
        "project_id": project_id,
        "project_type": title_values[1],
        "project_name": title_values[2],
        "title": title_values,
        "team": [],
        "purchases": [],
    }

    # Команда: A:R. Строки с пользовательскими данными сохраняем,
    # включая вакансии и текстовые пояснения.
    team_ws = workbook[TEAM_SHEET]
    expected_team = [
        "Сотрудник", "Роль", "Доля ставки", "Рабочих дней в месяце",
        1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12,
        "Трудозатраты, месяцы", "Доля рабочего времени на проекте"
    ]
    actual_team = [team_ws.cell(1, col).value for col in range(1, 19)]
    if actual_team != expected_team:
        add_issue(logs, "Предупреждение", filename, project_id, TEAM_SHEET,
                  "A1:R1", "Заголовки команды",
                  "Заголовки отличаются от эталона. Данные читаются по позициям A:R.",
                  str(actual_team), None, "Проверить изменения структуры листа.")

    for row_num in range(2, team_ws.max_row + 1):
        values = [team_ws.cell(row_num, col).value for col in range(1, 19)]
        if not has_user_data(values):
            continue

        employee = clean(values[0])
        rate = to_number(values[2])
        monthly = values[4:16]
        working_days = math.floor(21 * rate + 0.5) if rate is not None and rate >= 0 else None

        numeric_days = []
        unusual_cells = []
        for month_index, value in enumerate(monthly, start=5):
            if clean(value) is None or (isinstance(value, str) and value.strip() == "-"):
                continue
            number = to_number(value)
            if number is None:
                unusual_cells.append((month_index, value))
            else:
                numeric_days.append(number)

        # Нечисловые значения (например, 4*) не трактуем как ноль:
        # Q/R не рассчитываем, чтобы не выдавать неполный результат за точный.
        if unusual_cells:
            effort_months = None
            share = None
        else:
            total_days = sum(numeric_days)
            effort_months = total_days / 21
            dash_count = sum(
                1 for value in monthly
                if isinstance(value, str) and value.strip() == "-"
            )
            denominator = (12 - dash_count) * working_days if working_days else None
            share = total_days / denominator if denominator else None

        output_row = (
            values[:3] + [working_days] + monthly +
            [effort_months, share, project_id, filename,
             project["project_type"], project["project_name"]]
        )
        project["team"].append(output_row)

        if rate is None and clean(values[2]) is not None:
            add_issue(logs, "Ошибка", filename, project_id, TEAM_SHEET,
                      f"C{row_num}", employee or "Строка команды",
                      "Доля ставки не является числом.", values[2], None)

        if clean(values[0]) is None and any(clean(v) is not None for v in values[1:]):
            add_issue(logs, "Предупреждение", filename, project_id, TEAM_SHEET,
                      f"A{row_num}", "Строка без ФИО",
                      "Строка сохранена в команде, но не содержит ФИО.",
                      None, None, "Проверить, является ли строка пояснением или неполной записью.")

        for col_num, original in unusual_cells:
            add_issue(logs, "Предупреждение", filename, project_id, TEAM_SHEET,
                      f"{get_column_letter(col_num)}{row_num}", employee or "Строка команды",
                      "Нечисловая помесячная загрузка",
                      "Значение сохранено как есть; трудозатраты и доля по этой строке не рассчитаны.",
                      original, None, "Уточнить значение. После уточнения пересчитать Q и R.")

    # Закупки: строго сохраняем согласованную структуру A:L.
    # Дополнительные столбцы источника не подмешиваем в выходные 17 колонок.
    purchase_ws = workbook[PURCHASE_SHEET]
    expected_purchase = [
        "ОЦДИ", "Категория закупок", "Исполнители внутренних услуг",
        "Что закупаем", "Цена", "Количество", "Сумма, руб.",
        "Дата поставки", "ФЛС", "Потрачено", "ZAKUP", "Комментарий"
    ]
    actual_purchase = [purchase_ws.cell(1, col).value for col in range(1, 13)]
    if actual_purchase != expected_purchase:
        add_issue(logs, "Предупреждение", filename, project_id, PURCHASE_SHEET,
                  "A1:L1", "Заголовки закупок",
                  "Заголовки отличаются от эталона. Данные читаются по позициям A:L.",
                  str(actual_purchase), None, "Проверить изменения структуры листа.")

    for row_num in range(2, purchase_ws.max_row + 1):
        values = [purchase_ws.cell(row_num, col).value for col in range(1, 13)]
        if not has_user_data(values):
            continue

        category = clean(values[1])
        executor = clean(values[2])
        item = clean(values[3])
        price = to_number(values[4])
        quantity = to_number(values[5])
        source_sum_raw = values[6]
        source_sum = to_number(source_sum_raw)
        calculated_sum = price * quantity if price is not None and quantity is not None else None
        ocdi = "да" if category == "Оборудование" and price is not None and price > 500000 else "нет"
        subject = item or category or f"Строка {row_num}"

        if category is None:
            add_issue(logs, "Ошибка", filename, project_id, PURCHASE_SHEET,
                      f"B{row_num}", subject, "Не заполнена обязательная категория закупок.",
                      None, None)
        elif category not in KNOWN_CATEGORIES:
            add_issue(logs, "Предупреждение", filename, project_id, PURCHASE_SHEET,
                      f"B{row_num}", subject, "Неизвестная категория закупок.",
                      category, category, "Категория сохранена; проверить классификацию.")

        if category == "Внутренние услуги" and executor is None:
            add_issue(logs, "Ошибка", filename, project_id, PURCHASE_SHEET,
                      f"C{row_num}", subject,
                      "Для категории «Внутренние услуги» не указан исполнитель.", None, None)

        if item is None:
            add_issue(logs, "Ошибка", filename, project_id, PURCHASE_SHEET,
                      f"D{row_num}", subject, "Не заполнено поле «Что закупаем».",
                      None, calculated_sum)
        if price is None:
            add_issue(logs, "Ошибка", filename, project_id, PURCHASE_SHEET,
                      f"E{row_num}", subject, "Цена отсутствует или не является числом.",
                      values[4], calculated_sum)
        if quantity is None:
            add_issue(logs, "Ошибка", filename, project_id, PURCHASE_SHEET,
                      f"F{row_num}", subject, "Количество отсутствует или не является числом.",
                      values[5], calculated_sum)

        # В исходниках G обычно содержит формулу =Eстрока*Fстрока.
        # Это ожидаемая формула, а не отсутствие суммы. Если там число — сверяем.
        if isinstance(source_sum_raw, str) and source_sum_raw.startswith("="):
            normalized_formula = source_sum_raw.replace("$", "").replace(" ", "").upper()
            expected_formula = f"=E{row_num}*F{row_num}".upper()
            if normalized_formula != expected_formula:
                add_issue(logs, "Предупреждение", filename, project_id, PURCHASE_SHEET,
                          f"G{row_num}", subject,
                          "Формула исходной суммы отличается от ожидаемой E×F.",
                          source_sum_raw, calculated_sum,
                          "Проверить формулу исходника; в итог записан собственный расчёт.")
        elif source_sum is None:
            add_issue(logs, "Ошибка", filename, project_id, PURCHASE_SHEET,
                      f"G{row_num}", subject, "Исходная сумма отсутствует или не является числом.",
                      source_sum_raw, calculated_sum,
                      "В итог записана сумма E×F, если оба значения доступны.")
        elif calculated_sum is not None and not math.isclose(
            source_sum, calculated_sum, rel_tol=1e-8, abs_tol=0.01
        ):
            add_issue(logs, "Ошибка", filename, project_id, PURCHASE_SHEET,
                      f"G{row_num}", subject, "Исходная сумма не совпадает с ценой × количеством.",
                      source_sum, calculated_sum,
                      "В итог записана пересчитанная сумма.")

        project_name_id = (
            f"{project_id} {project['project_name'] or ''}".strip()
            if project_id else project["project_name"]
        )
        project["purchases"].append([
            ocdi, category, executor, item, values[4], values[5], calculated_sum,
            values[7], values[8], values[9], values[10], values[11],
            project_id, filename, project["project_type"], project["project_name"],
            project_name_id
        ])

    return project


# -------------------- ФОРМИРОВАНИЕ ИТОГОВОГО EXCEL --------------------
def build_output(projects, logs):
    title_rows, team_rows, purchase_rows = [], [], []
    seen_ids = set()

    for project in projects:
        project_id = project["project_id"]
        if project_id and project_id in seen_ids:
            add_issue(logs, "Ошибка", project["filename"], project_id, TITLE_SHEET,
                      "B1", "Повтор ID проекта",
                      "Такой Project_ID уже встречался в другой загруженной книге.",
                      project_id, None, "Проверить, не загружен ли дубликат проекта.")
        if project_id:
            seen_ids.add(project_id)

        totals = defaultdict(float)
        for row in project["purchases"]:
            category, amount, ocdi = row[1], row[6], row[0]
            if amount is None:
                continue
            if category == "Оборудование":
                target = "Оборудование (ОЦДИ)" if ocdi == "да" else "Оборудование"
                totals[target] += amount
            elif category:
                totals[category] += amount

        internal = totals["Внутренние услуги"]
        shop = totals["Магазинчик"]
        equipment = totals["Оборудование"]
        consumables = totals["Расходники"]
        services = totals["Услуги"]
        publications = totals["Публикации"]
        travel = totals["Командировки"]
        equipment_ocdi = totals["Оборудование (ОЦДИ)"]

        # В бюджет входят все рассчитанные суммы, кроме внутренних услуг,
        # магазинчика и оборудования с ОЦДИ.
        budget = sum(
            amount for category, amount in totals.items()
            if category not in {"Внутренние услуги", "Магазинчик", "Оборудование (ОЦДИ)"}
        )

        title_rows.append(
            project["title"] + [
                budget, None, None, internal, shop, equipment,
                consumables, services, publications, travel,
                equipment_ocdi, project["filename"]
            ]
        )
        team_rows.extend(project["team"])
        purchase_rows.extend(project["purchases"])

    # Классификация передаётся из интерфейса и уже добавлена в последний столбец Команды.
    # Формируем своды по подтверждённым типам.
    employee_months = defaultdict(lambda: [0.0] * 12)
    employee_names = {}
    vacancy_rows = []

    for row in team_rows:
        name = clean(row[0])
        record_type = row[22] if len(row) > 22 else "Вакансия"
        if record_type == "Сотрудник":
            key = normalize_record(name)
            if not key:
                # Пустое поле ФИО не может быть сотрудником; оставляем в вакансиях.
                record_type = "Вакансия"
                row[22] = record_type
            else:
                employee_names.setdefault(key, name)
                for month_idx, value in enumerate(row[4:16]):
                    number = to_number(value)
                    if number is not None:
                        employee_months[key][month_idx] += number
        if record_type == "Вакансия":
            vacancy_rows.append([
                name, row[1], row[2], row[3], *row[4:16],
                sum(to_number(v) or 0.0 for v in row[4:16]),
                row[18], row[19], row[20], row[21]
            ])

    team_summary_rows = []
    for key, months in sorted(employee_months.items(), key=lambda item: employee_names[item[0]].casefold()):
        team_summary_rows.append([employee_names[key], *months, sum(months)])

    vacancy_headers = [
        "Вакансия / запись", "Роль", "Доля ставки", "Рабочих дней в месяце",
        "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12",
        "Итого за год", "Project_ID", "Filename", "Тип проекта", "Название проекта"
    ]
    team_summary_headers = ["ФИО", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "Итого за год"]

    output = Workbook()
    output.remove(output.active)

    sheets = [
        ("Титульные", TITLE_HEADERS, title_rows),
        ("Команда", TEAM_HEADERS, team_rows),
        ("Свод команды", team_summary_headers, team_summary_rows),
        ("Свод вакансий", vacancy_headers, vacancy_rows),
        ("Закупки", PURCHASE_HEADERS, purchase_rows),
        ("Журнал ошибок", LOG_HEADERS, logs),
    ]

    for sheet_name, headers, rows in sheets:
        ws = output.create_sheet(sheet_name)
        ws.append(headers)
        for row in rows:
            ws.append(list(row))
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 34
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="244062")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for col_idx in range(1, ws.max_column + 1):
            letter = get_column_letter(col_idx)
            sample = [
                len(str(ws.cell(r, col_idx).value or ""))
                for r in range(1, min(ws.max_row, 150) + 1)
            ]
            ws.column_dimensions[letter].width = min(42, max(12, max(sample, default=12) + 2))

    # Мягкая подсветка месячной загрузки команды: >21 — красный, <21 — синий.
    ws_summary = output["Свод команды"]
    red_fill = PatternFill("solid", fgColor="F4CCCC")
    blue_fill = PatternFill("solid", fgColor="CFE2F3")
    for row_idx in range(2, ws_summary.max_row + 1):
        for col_idx in range(2, 14):
            cell = ws_summary.cell(row_idx, col_idx)
            number = to_number(cell.value)
            if number is not None and number > 21:
                cell.fill = red_fill
            elif number is not None and number < 21:
                cell.fill = blue_fill

    if not logs:
        ws = output["Журнал ошибок"]
        ws.append(["Нет ошибок", None, None, None, None, None,
                   "Проверка завершена", "Ошибок и предупреждений не обнаружено."])

    buffer = io.BytesIO()
    output.save(buffer)
    return buffer.getvalue()


# -------------------- ИНТЕРФЕЙС --------------------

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
                add_issue(
                    issues, "Ошибка", uploaded.name, None, "Обработка файла", "-",
                    "Непредвиденная ошибка", repr(exc), traceback.format_exc(), None,
                    "Файл пропущен; остальные файлы продолжают обрабатываться."
                )
            progress.progress(index / len(uploaded_files))
        st.session_state.projects_for_build = projects
        st.session_state.analysis_logs = issues
        unique_values = {}
        for project in projects:
            for row in project["team"]:
                raw_name = clean(row[0])
                key = normalize_record(raw_name)
                if key not in unique_values:
                    unique_values[key] = {"value": raw_name, "count": 0}
                unique_values[key]["count"] += 1
        st.session_state.classification_counts = {
            key: item["count"] for key, item in unique_values.items()
        }
        st.session_state.classification_map = {
            key: suggest_record_type(item["value"]) for key, item in unique_values.items()
        }
        st.rerun()

if st.session_state.projects_for_build is not None:
    projects = st.session_state.projects_for_build
    classification = st.session_state.classification_map
    st.subheader("Проверка распределения команды")
    st.caption(
        "Каждое уникальное значение из поля «Сотрудник» показано один раз. "
        "Выбранный тип применится ко всем совпадающим строкам во всех проектах."
    )
    if not classification:
        st.info("В загруженных проектах нет заполненных или пустых строк команды для классификации.")
    else:
        filter_type = st.radio(
            "Показать", ["Все", "Сотрудник", "Вакансия"], horizontal=True,
            key="classification_filter"
        )
        counts = {
            "Сотрудник": sum(1 for value in classification.values() if value == "Сотрудник"),
            "Вакансия": sum(1 for value in classification.values() if value == "Вакансия"),
        }
        st.caption(f"Уникальных значений: {len(classification)} · Сотрудников: {counts['Сотрудник']} · Вакансий: {counts['Вакансия']}")
        for index, (key, record_type) in enumerate(list(classification.items())):
            if filter_type != "Все" and record_type != filter_type:
                continue
            raw_value = next(
                (clean(row[0]) for project in projects for row in project["team"]
                 if normalize_record(clean(row[0])) == key), None
            )
            display_value = str(raw_value) if raw_value is not None else "(пустое значение ФИО)"
            occurrence_count = st.session_state.classification_counts.get(key, 0)
            left, right = st.columns([4, 1.4])
            left.write(f"**{display_value}**  ·  {occurrence_count} строк(и)")
            options = ["Вакансия"] if not key else ["Сотрудник", "Вакансия"]
            chosen = right.selectbox(
                "Тип записи", options,
                index=0 if record_type == "Сотрудник" and key else len(options) - 1,
                key=f"record_type_{index}_{key}"
            )
            classification[key] = chosen

    col1, col2 = st.columns(2)
    with col1:
        if st.button("↻ Сбросить анализ и загрузить заново", use_container_width=True):
            st.session_state.projects_for_build = None
            st.session_state.classification_map = {}
            st.session_state.classification_counts = {}
            st.session_state.analysis_logs = []
            st.rerun()
    with col2:
        build_confirmed = st.button(
            "▶ Подтвердить классификацию и собрать Excel",
            type="primary", use_container_width=True,
            disabled=(len(projects) == 0)
        )

    if build_confirmed:
        issues = list(st.session_state.analysis_logs)
        for project in projects:
            for row in project["team"]:
                row.append(classification.get(normalize_record(clean(row[0])), "Вакансия"))
        try:
            excel_bytes = build_output(projects, issues)
            error_count = sum(1 for item in issues if item[0] == "Ошибка")
            warning_count = sum(1 for item in issues if item[0] == "Предупреждение")
            st.success(f"Сборка завершена: обработано проектов {len(projects)}.")
            col1, col2, col3 = st.columns(3)
            col1.metric("Проектов", len(projects))
            col2.metric("Ошибок", error_count)
            col3.metric("Предупреждений", warning_count)
            st.download_button(
                "⬇ Скачать итоговый Excel", data=excel_bytes,
                file_name="Итоговая_сборка_бюджета.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            if issues:
                st.subheader("Журнал проверки")
                st.dataframe(pd.DataFrame(issues, columns=LOG_HEADERS), use_container_width=True, hide_index=True)
            else:
                st.success("Ошибок и предупреждений не обнаружено.")
        except Exception:
            st.error("Не удалось сформировать итоговый Excel.")
            st.code(traceback.format_exc())
else:
    st.info("После загрузки файлов нажмите «Проанализировать записи команды», проверьте классификацию и запустите сборку.")
