import asyncio
import json
import logging
import os
import re
from copy import copy
from datetime import datetime
from pathlib import Path

from docx import Document
from dotenv import load_dotenv
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from telegram import ReplyKeyboardMarkup, ReplyKeyboardRemove, Update
from telegram.error import NetworkError, TimedOut
from telegram.request import HTTPXRequest
from telegram.ext import (
    Application,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
    MessageHandler,
    filters,
)

# ===================================================================
# ====================== КРАСИВЫЙ ЛОГГЕР ======================
# ===================================================================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s │ %(levelname)-7s │ %(name)s │ %(message)s",
    datefmt="%d.%m.%Y %H:%M:%S",
)
log = logging.getLogger("docs_bot")

# ====================== ЗАПУСК ======================
ROOT = Path(__file__).resolve().parent
load_dotenv(ROOT / ".env")
TEMPLATES = ROOT / "templates"
OUTPUT = ROOT / "output"
OUTPUT.mkdir(exist_ok=True)

TOKEN = os.getenv("BOT_TOKEN", "").strip()
ALLOWED_USER_IDS = {
    int(x.strip())
    for x in os.getenv("ALLOWED_USER_IDS", "").split(",")
    if x.strip().isdigit()
}

log.info("🚀 Документный бот запущен и готов к работе")
log.info("✅ Разрешённые пользователи: %s", ALLOWED_USER_IDS)

# ===================================================================
# ====================== КОНСТАНТЫ ======================
# ===================================================================
KIND, MOVE_DATE, MOVE_PURPOSE, MOVE_RESPONSIBLE = range(4)
ACC_DATE, ACC_RESPONSIBLE, ACC_SELECT, ACC_NEW, ACC_DELETE = range(4, 9)

IMPORT_TEMPLATE = TEMPLATES / "import_template.docx"
EXPORT_TEMPLATE = TEMPLATES / "export_template.docx"
ACC_TEMPLATE = TEMPLATES / "accreditation_template.xlsx"
EMPLOYEE_DB = ROOT / "employees.json"

FIXED_MOVE = {
    "org": "ООО «Звезда»",
    "gate": "7.2",
    "purpose_import": "оборудования для оснащения хлебопекарного производства",
    "purpose_export": "продуктов хлебопекарного производства",
}
FIXED_ACC = {
    "Название организации": "Гастрономические ряды",
    "Павильон проведения работ": "7 Гастроряды",
    "ФИО, телефон ответственного, получающего браслеты": "",
}

ACC_HEADERS = [
    "Фамилия (на рус.)",
    "Фамилия (на англ.)",
    "Имя (на рус.)",
    "Имя (на англ.)",
    "Отчество (на рус.)",
    "Дата рождения",
    "Серия паспорта",
    "Номер паспорта",
    "Название организации",
    "Должность",
    "Ответственное лицо от Дирекции",
    "Дата проведения работ",
    "Павильон проведения работ",
    "ФИО, телефон ответственного, получающего браслеты",
]
ACC_PROMPTS = [
    "Фамилия сотрудника на русском:",
    "Имя сотрудника на русском:",
    "Отчество сотрудника (если нет — поставьте «-»):",
    "Дата рождения сотрудника (ДД.ММ.ГГГГ):",
    "Серия паспорта (4 цифры):",
    "Номер паспорта (6 цифр):",
    "Должность сотрудника:",
]

CYRILLIC_MAP = {
    "а": "a",
    "б": "b",
    "в": "v",
    "г": "g",
    "д": "d",
    "е": "e",
    "ё": "e",
    "ж": "zh",
    "з": "z",
    "и": "i",
    "й": "y",
    "к": "k",
    "л": "l",
    "м": "m",
    "н": "n",
    "о": "o",
    "п": "p",
    "р": "r",
    "с": "s",
    "т": "t",
    "у": "u",
    "ф": "f",
    "х": "kh",
    "ц": "ts",
    "ч": "ch",
    "ш": "sh",
    "щ": "shch",
    "ъ": "",
    "ы": "y",
    "ь": "",
    "э": "e",
    "ю": "yu",
    "я": "ya",
}


# ===================================================================
# ====================== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ======================
# ===================================================================
async def send_document_with_retry(
    message, path: Path, caption: str, attempts: int = 3
):
    for attempt in range(1, attempts + 1):
        try:
            with path.open("rb") as document:
                result = await message.reply_document(
                    document=document,
                    filename=path.name,
                    caption=caption,
                    connect_timeout=30,
                    read_timeout=60,
                    write_timeout=120,
                    pool_timeout=30,
                )
            try:
                path.unlink(missing_ok=True)
            except OSError:
                log.exception("Не удалось удалить отправленный файл %s", path)
            return result
        except (TimedOut, NetworkError):
            if attempt >= attempts:
                raise
            delay = 2**attempt
            log.warning(
                "Не удалось отправить файл %s (попытка %s/%s). Повтор через %s сек.",
                path.name,
                attempt,
                attempts,
                delay,
            )
            await asyncio.sleep(delay)


def keyboard(rows):
    return ReplyKeyboardMarkup(
        [[text] for text in rows], resize_keyboard=True, one_time_keyboard=False
    )


def allowed(update):
    user = update.effective_user
    return bool(user and ALLOWED_USER_IDS and user.id in ALLOWED_USER_IDS)


async def guard(update):
    if allowed(update):
        return True
    await update.effective_message.reply_text("У вас нет доступа к этому боту.")
    return False


def parse_date(value):
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(value.strip(), fmt).date()
        except ValueError:
            pass
    raise ValueError("Введите дату в формате ДД.ММ.ГГГГ.")


def safe_filename(value):
    value = re.sub(r"[^\wА-Яа-яЁё.-]+", "_", value.strip(), flags=re.UNICODE)
    return value[:50] or "document"


def transliterate_russian(value):
    result = []
    for char in value.strip():
        translated = CYRILLIC_MAP.get(char.lower())
        if translated is None:
            result.append(char)
        elif char.isupper():
            result.append(translated.capitalize())
        else:
            result.append(translated)
    return "".join(result)


def replace_paragraph_text(paragraph, text):
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(text)


def make_move_docx(kind, data, items, output_path):
    template = IMPORT_TEMPLATE if kind == "import" else EXPORT_TEMPLATE
    doc = Document(str(template))
    action = "ввоз" if kind == "import" else "вывоз"
    purpose = (
        FIXED_MOVE["purpose_import"]
        if kind == "import"
        else FIXED_MOVE["purpose_export"]
    )
    date_text = parse_date(data["date"]).strftime("%d.%m.%Y")

    title = next(p for p in doc.paragraphs if "Прошу" in p.text)
    gate = next(p for p in doc.paragraphs if "монтажные ворота" in p.text)
    replace_paragraph_text(
        title,
        f"Прошу согласовать {action} {purpose}, компанией {FIXED_MOVE['org']}, {date_text} г",
    )
    replace_paragraph_text(
        gate,
        f"через монтажные ворота {FIXED_MOVE['gate']}, согласно следующего списка :",
    )

    gate_index = next(
        i for i, p in enumerate(doc.paragraphs) if "монтажные ворота" in p.text
    )
    existing = [p for p in doc.paragraphs[gate_index + 1 :] if p.text.strip()]
    formatted = (
        [f"{i}. {item}" for i, item in enumerate(items, 1)]
        if kind == "import"
        else items
    )

    if existing:
        item_p = existing[0]
        replace_paragraph_text(item_p, formatted[0])
        for extra in existing[1:]:
            replace_paragraph_text(extra, "")
    else:
        item_p = doc.add_paragraph(formatted[0])

    for item in formatted[1:]:
        p = doc.add_paragraph(item)
        item_p._p.addnext(p._p)
        item_p = p

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if "Поварова" in paragraph.text:
                        replace_paragraph_text(paragraph, data["responsible"])
    doc.save(str(output_path))


def copy_row_style(ws, source_row, target_row, max_col):
    for col in range(1, max_col + 1):
        src, dst = ws.cell(source_row, col), ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
    if ws.row_dimensions[source_row].height:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def make_accreditation_xlsx(people, output_path):
    wb = load_workbook(ACC_TEMPLATE)
    ws = wb[wb.sheetnames[0]]
    max_col = len(ACC_HEADERS)
    for c, header in enumerate(ACC_HEADERS, 1):
        ws.cell(1, c).value = header
    for row in ws.iter_rows(
        min_row=2, max_row=max(ws.max_row, 2), min_col=1, max_col=max_col
    ):
        for cell in row:
            cell.value = None

    for row_idx, person in enumerate(people, 2):
        person.update(FIXED_ACC)
        if row_idx > 2:
            copy_row_style(ws, 2, row_idx, max_col)
        for col_idx, header in enumerate(ACC_HEADERS, 1):
            value = person.get(header, "")
            if header in ("Дата рождения", "Дата проведения работ") and value:
                value = parse_date(str(value)).strftime("%d.%m.%Y")
                ws.cell(row_idx, col_idx).number_format = "@"
            ws.cell(row_idx, col_idx).value = value
            ws.cell(row_idx, col_idx).alignment = Alignment(
                horizontal=(
                    "center"
                    if header
                    in (
                        "Дата рождения",
                        "Серия паспорта",
                        "Номер паспорта",
                        "Дата проведения работ",
                    )
                    else "left"
                ),
                vertical="center",
                wrap_text=True,
            )

    for r in range(2, len(people) + 2):
        ws.cell(r, 7).number_format = ws.cell(r, 8).number_format = "@"
        ws.cell(r, 7).value = str(people[r - 2].get("Серия паспорта", ""))
        ws.cell(r, 8).value = str(people[r - 2].get("Номер паспорта", ""))

    ws.freeze_panes = "A2"
    wb.save(str(output_path))


def load_employee_db():
    if EMPLOYEE_DB.exists():
        try:
            return json.loads(EMPLOYEE_DB.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_employee_db(db):
    EMPLOYEE_DB.write_text(
        json.dumps(db, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def employee_key(person):
    return f"{person.get('Серия паспорта','')}-{person.get('Номер паспорта','')}".strip(
        "-"
    )


def import_employee_examples():
    db = load_employee_db()
    for path in (ROOT / "pr").glob("*.xlsx"):
        try:
            wb = load_workbook(path, data_only=True)
            ws = wb[wb.sheetnames[0]]
            for row in ws.iter_rows(min_row=2, values_only=True):
                surname = str(row[0]).strip() if row[0] else ""
                if not surname:
                    continue
                person = {
                    "Фамилия (на рус.)": surname,
                    "Фамилия (на англ.)": (
                        str(row[1]).strip()
                        if row[1]
                        else transliterate_russian(surname)
                    ),
                    "Имя (на рус.)": str(row[2]).strip() if row[2] else "",
                    "Имя (на англ.)": (
                        str(row[3]).strip()
                        if row[3]
                        else transliterate_russian(str(row[2]).strip())
                    ),
                    "Отчество (на рус.)": str(row[4]).strip() if row[4] else "-",
                    "Дата рождения": (
                        row[5].strftime("%d.%m.%Y")
                        if hasattr(row[5], "strftime")
                        else str(row[5] or "")
                    ),
                    "Серия паспорта": str(row[6]).strip() if row[6] is not None else "",
                    "Номер паспорта": str(row[7]).strip() if row[7] is not None else "",
                    "Название организации": (
                        str(row[8]).strip()
                        if row[8]
                        else FIXED_ACC["Название организации"]
                    ),
                    "Должность": str(row[9]).strip() if row[9] else "Без должности",
                }
                key = employee_key(person)
                if key and key != "-":
                    db[key] = person
        except Exception:
            log.exception("Failed employee import: %s", path)
    save_employee_db(db)
    return db


# ====================== ОБРАБОТЧИКИ ======================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await guard(update):
        return ConversationHandler.END
    context.user_data.clear()
    log_user(update, "ОТКРЫЛ БОТА", "/start")
    await update.message.reply_text(
        "Выберите действие:",
        reply_markup=keyboard(
            ["Заявка на ввоз", "Заявка на вывоз", "Список аккредитации"]
        ),
    )
    return KIND


async def choose_action(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    context.user_data.clear()
    if text == "Заявка на ввоз":
        context.user_data["kind"] = "import"
    elif text == "Заявка на вывоз":
        context.user_data["kind"] = "export"
    elif text == "Список аккредитации":
        context.user_data["people"] = []
        await update.message.reply_text(
            "Введите общую дату проведения работ (ДД.ММ.ГГГГ):",
            reply_markup=ReplyKeyboardRemove(),
        )
        return ACC_DATE
    else:
        await update.message.reply_text(
            "Выберите действие с клавиатуры:",
            reply_markup=keyboard(
                ["Заявка на ввоз", "Заявка на вывоз", "Список аккредитации"]
            ),
        )
        return KIND

    await update.message.reply_text(
        "Введите дату заявки (ДД.ММ.ГГГГ):", reply_markup=ReplyKeyboardRemove()
    )
    return MOVE_DATE


async def move_date_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        parse_date(update.message.text)
    except ValueError as e:
        await update.message.reply_text(str(e))
        return MOVE_DATE
    context.user_data["date"] = update.message.text.strip()
    await update.message.reply_text(
        "Укажите, что ввозим или вывозим, по позициям с новой строки:"
    )
    return MOVE_PURPOSE


async def move_purpose_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    items = [line.strip() for line in update.message.text.splitlines() if line.strip()]
    if not items:
        await update.message.reply_text("Укажите хотя бы одну позицию.")
        return MOVE_PURPOSE
    context.user_data["move_items"] = items
    await update.message.reply_text(
        "Выберите ответственного:",
        reply_markup=keyboard(["Поварова Т.В.", "Волков А.Г."]),
    )
    return MOVE_RESPONSIBLE


async def move_responsible_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    value = update.message.text.strip()
    if value not in ("Поварова Т.В.", "Волков А.Г."):
        await update.message.reply_text(
            "Выберите Поварова Т.В. или Волков А.Г.:",
            reply_markup=keyboard(["Поварова Т.В.", "Волков А.Г."]),
        )
        return MOVE_RESPONSIBLE

    context.user_data["responsible"] = value
    log_user(update, "ВЫБРАЛ ОТВЕТСТВЕННОГО", value)

    kind = context.user_data["kind"]
    action = "Ввоз" if kind == "import" else "Вывоз"
    date_text = parse_date(context.user_data["date"]).strftime("%d.%m.%y")
    path = OUTPUT / f"{action} Пекарня {date_text}.docx"

    try:
        make_move_docx(kind, context.user_data, context.user_data["move_items"], path)
        await send_document_with_retry(
            update.message, path, f"Готово: заявка на {action.lower()}."
        )
        log_user(update, "СОЗДАЛ ЗАЯВКУ", path.name)
    except Exception:
        log.exception("Failed move document")
        await update.message.reply_text("Не удалось создать Word-файл.")

    await update.message.reply_text(
        "Выберите следующее действие:",
        reply_markup=keyboard(
            ["Заявка на ввоз", "Заявка на вывоз", "Список аккредитации"]
        ),
    )
    return KIND


async def acc_date_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        parse_date(update.message.text)
    except ValueError as e:
        await update.message.reply_text(str(e))
        return ACC_DATE
    context.user_data["accreditation_date"] = update.message.text.strip()
    log_user(
        update, "ВВЁЛ ОБЩУЮ ДАТУ АККРЕДИТАЦИИ", context.user_data["accreditation_date"]
    )
    await update.message.reply_text(
        "Выберите ответственного:",
        reply_markup=keyboard(["Поварова Т.В.", "Волков А.Г."]),
    )
    return ACC_RESPONSIBLE


def employee_keyboard(context):
    db = import_employee_examples()
    context.user_data["employee_db"] = db
    rows = ["Сформировать Excel", "Добавить нового", "Удалить сотрудника"]

    grouped = {}
    for person in db.values():
        grouped.setdefault(person.get("Должность", "Без должности"), []).append(person)

    for role in sorted(grouped):
        rows.append(f"Все — {role}")
        for person in sorted(grouped[role], key=lambda p: p["Фамилия (на рус.)"]):
            rows.append(f'{person["Фамилия (на рус.)"]} {person["Имя (на рус.)"]}')

    rows.append("Отмена")
    return keyboard(rows)


async def acc_responsible_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    value = update.message.text.strip()
    if value not in ("Поварова Т.В.", "Волков А.Г."):
        await update.message.reply_text(
            "Выберите Поварова Т.В. или Волков А.Г.:",
            reply_markup=keyboard(["Поварова Т.В.", "Волков А.Г."]),
        )
        return ACC_RESPONSIBLE

    context.user_data["responsible"] = value
    log_user(update, "ВЫБРАЛ ОТВЕТСТВЕННОГО АККРЕДИТАЦИИ", value)

    await update.message.reply_text(
        "Выберите сотрудника или действие:", reply_markup=employee_keyboard(context)
    )
    return ACC_SELECT


async def acc_select_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    db = context.user_data.get("employee_db", import_employee_examples())

    if text == "Отмена":
        await update.message.reply_text("Аккредитация отменена.")
        return KIND

    if text == "Сформировать Excel":
        people = context.user_data.get("people", [])
        if not people:
            await update.message.reply_text(
                "Сначала выберите хотя бы одного сотрудника."
            )
            return ACC_SELECT

        first = people[0]
        date_text = parse_date(first["Дата проведения работ"]).strftime("%d.%m.%y")
        surname = safe_filename(first["Фамилия (на рус.)"])
        path = OUTPUT / f"Список аккредитации {surname} {date_text}.xlsx"

        try:
            make_accreditation_xlsx(people, path)
            await send_document_with_retry(
                update.message, path, f"Готово: аккредитация на {len(people)} чел."
            )
            log_user(
                update,
                "СОЗДАЛ АККРЕДИТАЦИЮ",
                f"файл={path.name}; сотрудников={len(people)}",
            )
        except Exception:
            log.exception("Failed accreditation")
            await update.message.reply_text("Не удалось создать Excel-файл.")

        await update.message.reply_text(
            "Выберите следующее действие:",
            reply_markup=keyboard(
                ["Заявка на ввоз", "Заявка на вывоз", "Список аккредитации"]
            ),
        )
        return KIND

    if text == "Добавить нового":
        context.user_data["acc_index"] = 0
        context.user_data["current_person"] = {}
        await update.message.reply_text(
            ACC_PROMPTS[0], reply_markup=ReplyKeyboardRemove()
        )
        return ACC_NEW

    if text == "Удалить сотрудника":
        rows = [
            f'Удалить: {p["Фамилия (на рус.)"]} {p["Имя (на рус.)"]}'
            for p in db.values()
        ] + ["Назад"]
        await update.message.reply_text(
            "Выберите сотрудника:", reply_markup=keyboard(rows)
        )
        return ACC_DELETE

    if text.startswith("Все — "):
        role = text[len("Все — ") :]
        selected = [
            dict(p) for p in db.values() if p.get("Должность", "Без должности") == role
        ]
        for person in selected:
            person["Дата проведения работ"] = context.user_data["accreditation_date"]
            person["Ответственное лицо от Дирекции"] = context.user_data["responsible"]
            person.update(FIXED_ACC)
            if person not in context.user_data.setdefault("people", []):
                context.user_data["people"].append(person)
        await update.message.reply_text(
            f"Добавлено сотрудников: {len(selected)}.",
            reply_markup=employee_keyboard(context),
        )
        log_user(
            update,
            "ДОБАВИЛ СОТРУДНИКОВ ПО ДОЛЖНОСТИ",
            f"должность={role}; количество={len(selected)}",
        )
        return ACC_SELECT

    for person in db.values():
        name = f'{person["Фамилия (на рус.)"]} {person["Имя (на рус.)"]}'
        if text == name:
            selected = dict(person)
            selected["Дата проведения работ"] = context.user_data["accreditation_date"]
            selected["Ответственное лицо от Дирекции"] = context.user_data[
                "responsible"
            ]
            selected.update(FIXED_ACC)
            if selected not in context.user_data.setdefault("people", []):
                context.user_data["people"].append(selected)
            await update.message.reply_text(
                f"Добавлен сотрудник: {name}", reply_markup=employee_keyboard(context)
            )
            log_user(update, "ВЫБРАЛ СОТРУДНИКА", name)
            return ACC_SELECT

    await update.message.reply_text(
        "Выберите пункт с клавиатуры:", reply_markup=employee_keyboard(context)
    )
    return ACC_SELECT


async def acc_delete_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    if text == "Назад":
        await update.message.reply_text(
            "Выберите сотрудника:", reply_markup=employee_keyboard(context)
        )
        return ACC_SELECT
    if text.startswith("Удалить: "):
        name = text[len("Удалить: ") :]
        db = context.user_data.get("employee_db", load_employee_db())
        for key, person in list(db.items()):
            if f'{person["Фамилия (на рус.)"]} {person["Имя (на рус.)"]}' == name:
                db.pop(key, None)
                save_employee_db(db)
                await update.message.reply_text(
                    "Сотрудник удалён.", reply_markup=employee_keyboard(context)
                )
                log_user(update, "УДАЛИЛ СОТРУДНИКА ИЗ БАЗЫ", name)
                return ACC_SELECT
    await update.message.reply_text(
        "Выберите сотрудника для удаления:", reply_markup=employee_keyboard(context)
    )
    return ACC_SELECT


async def acc_new_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    idx = context.user_data["acc_index"]
    value = update.message.text.strip()
    if not value:
        await update.message.reply_text("Поле не должно быть пустым.")
        return ACC_NEW

    prompt = ACC_PROMPTS[idx]
    if prompt.startswith("Серия паспорта") and not re.fullmatch(r"\d{4}", value):
        await update.message.reply_text("Серия должна содержать 4 цифры.")
        return ACC_NEW
    if prompt.startswith("Номер паспорта") and not re.fullmatch(r"\d{6}", value):
        await update.message.reply_text("Номер должен содержать 6 цифр.")
        return ACC_NEW

    person = context.user_data["current_person"]
    fields = [
        "Фамилия (на рус.)",
        "Имя (на рус.)",
        "Отчество (на рус.)",
        "Дата рождения",
        "Серия паспорта",
        "Номер паспорта",
        "Должность",
    ]
    person[fields[idx]] = value

    if idx == 0:
        person["Фамилия (на англ.)"] = transliterate_russian(value)
    if idx == 1:
        person["Имя (на англ.)"] = transliterate_russian(value)
    if idx in (3,):
        try:
            parse_date(value)
        except ValueError as e:
            await update.message.reply_text(str(e))
            return ACC_NEW

    idx += 1
    context.user_data["acc_index"] = idx
    if idx < len(ACC_PROMPTS):
        await update.message.reply_text(f"{idx+1}/7. {ACC_PROMPTS[idx]}")
        return ACC_NEW

    person.update(FIXED_ACC)
    person["Дата проведения работ"] = context.user_data["accreditation_date"]
    person["Ответственное лицо от Дирекции"] = context.user_data["responsible"]

    db = load_employee_db()
    key = employee_key(person)
    if key and key != "-":
        db[key] = person
        save_employee_db(db)

    if person not in context.user_data.setdefault("people", []):
        context.user_data["people"].append(person)

    await update.message.reply_text(
        "Новый сотрудник добавлен.", reply_markup=employee_keyboard(context)
    )
    return ACC_SELECT


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Отменено.")
    context.user_data.clear()
    return KIND


async def myid(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(f"Ваш Telegram ID: {update.effective_user.id}")


def log_user(update: Update, action: str, details: str = ""):
    user = update.effective_user
    name = " ".join(
        filter(
            None,
            [
                user.full_name if user else "",
                f"(@{user.username})" if user and user.username else "",
            ],
        )
    ).strip()
    user_id = user.id if user else "?"
    suffix = f" | {details}" if details else ""
    log.info(
        "ПОЛЬЗОВАТЕЛЬ=%s | ID=%s | ДЕЙСТВИЕ=%s%s",
        name or "Неизвестно",
        user_id,
        action,
        suffix,
    )


# ====================== ЗАПУСК БОТА ======================
def main():
    if not TOKEN:
        raise SystemExit("Не задан BOT_TOKEN")

    bot_request = HTTPXRequest(
        connection_pool_size=10,
        connect_timeout=30,
        read_timeout=60,
        write_timeout=120,
        media_write_timeout=120,
        pool_timeout=30,
    )
    updates_request = HTTPXRequest(
        connection_pool_size=5,
        connect_timeout=30,
        read_timeout=40,
        write_timeout=30,
        pool_timeout=30,
    )

    app = (
        Application.builder()
        .token(TOKEN)
        .request(bot_request)
        .get_updates_request(updates_request)
        .build()
    )

    conv = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            KIND: [MessageHandler(filters.TEXT & ~filters.COMMAND, choose_action)],
            MOVE_DATE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, move_date_step)
            ],
            MOVE_PURPOSE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, move_purpose_step)
            ],
            MOVE_RESPONSIBLE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, move_responsible_step)
            ],
            ACC_DATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, acc_date_step)],
            ACC_RESPONSIBLE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, acc_responsible_step)
            ],
            ACC_SELECT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, acc_select_step)
            ],
            ACC_NEW: [MessageHandler(filters.TEXT & ~filters.COMMAND, acc_new_step)],
            ACC_DELETE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, acc_delete_step)
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
        allow_reentry=True,
    )

    app.add_handler(conv)
    app.add_handler(CommandHandler("myid", myid))

    try:
        asyncio.get_running_loop()
    except RuntimeError:
        asyncio.set_event_loop(asyncio.new_event_loop())

    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
