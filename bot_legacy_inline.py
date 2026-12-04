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
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
    MessageHandler,
    filters,
)

ROOT = Path(__file__).resolve().parent
load_dotenv(ROOT / ".env")
TEMPLATES = ROOT / "templates"
OUTPUT = ROOT / "output"
OUTPUT.mkdir(exist_ok=True)

TOKEN = os.getenv("BOT_TOKEN", "").strip()
# Example: ALLOWED_USER_IDS=123456789,987654321
ALLOWED_USER_IDS = {
    int(x.strip())
    for x in os.getenv("ALLOWED_USER_IDS", "").split(",")
    if x.strip().isdigit()
}

logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s", level=logging.INFO
)
log = logging.getLogger("docs_bot")

# Conversation states
KIND, DATE, PURPOSE, MOVE_RESPONSIBLE = range(4)
ACC_FIELDS, ACC_NEXT, EMPLOYEE_SELECT, ACC_RESPONSIBLE, ACC_DATE = range(4, 9)

IMPORT_TEMPLATE = ROOT / "pr" / "Ввоз Пекарня 03.12.26.docx"
EXPORT_TEMPLATE = ROOT / "pr" / "Вывоз Пекарня 26.11.26.docx"
ACC_TEMPLATE = TEMPLATES / "accreditation_template.xlsx"
EMPLOYEE_DB = ROOT / "employees.json"

FIXED_MOVE_DATA = {
    "org": "ООО «Звезда»",
    "gate": "7.2",
    "purpose_import": "оборудования для оснащения хлебопекарного производства",
    "purpose_export": "продуктов хлебопекарного производства",
}
FIXED_ACC_DATA = {
    "Название организации": "Гастрономические ряды",
    "Павильон проведения работ": "7 Гастроряды",
    "ФИО, телефон ответственного, получающего браслеты": "Ким Диана Дмитриевна, +79856331828",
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


def transliterate_russian(value: str) -> str:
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


def allowed(update: Update) -> bool:
    user = update.effective_user
    return bool(user and ALLOWED_USER_IDS and user.id in ALLOWED_USER_IDS)


async def guard(update: Update) -> bool:
    if not allowed(update):
        msg = update.effective_message
        if msg:
            if not ALLOWED_USER_IDS:
                await msg.reply_text(
                    "Бот закрыт, пока не настроен список доступа. Отправьте /myid, "
                    "добавьте свой числовой ID в ALLOWED_USER_IDS в файле .env и перезапустите бота."
                )
            else:
                await msg.reply_text(
                    "У вас нет доступа к этому боту. Обратитесь к администратору."
                )
        return False
    return True


def parse_date(value: str):
    value = value.strip()
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            pass
    raise ValueError("Введите дату в формате ДД.ММ.ГГГГ, например 08.12.2026.")


def safe_filename(value: str) -> str:
    value = re.sub(r"[^\wА-Яа-яЁё.-]+", "_", value.strip(), flags=re.UNICODE)
    return value[:50] or "document"


def replace_paragraph_text(paragraph, new_text: str):
    # Keep paragraph style and first run formatting as much as possible.
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def make_move_docx(kind: str, data: dict, items: list[str], output_path: Path):
    template = IMPORT_TEMPLATE if kind == "import" else EXPORT_TEMPLATE
    if not template.exists():
        raise FileNotFoundError(f"Не найден шаблон: {template}")

    doc = Document(str(template))
    action = "ввоз" if kind == "import" else "вывоз"
    purpose = (
        FIXED_MOVE_DATA["purpose_import"]
        if kind == "import"
        else FIXED_MOVE_DATA["purpose_export"]
    )
    company = FIXED_MOVE_DATA["org"]
    date_text = parse_date(data["date"]).strftime("%d.%m.%Y")
    gate = FIXED_MOVE_DATA["gate"]

    title_paragraph = next((p for p in doc.paragraphs if "Прошу" in p.text), None)
    gate_paragraph = next(
        (p for p in doc.paragraphs if "монтажные ворота" in p.text), None
    )
    if title_paragraph is None or gate_paragraph is None:
        raise ValueError("В шаблоне не найдены поля заявки.")

    replace_paragraph_text(
        title_paragraph,
        f"Прошу согласовать {action} {purpose}, компанией {company}, {date_text} г",
    )
    replace_paragraph_text(
        gate_paragraph,
        f"через монтажные ворота {gate}, согласно следующего списка :",
    )

    gate_index = next(
        idx
        for idx, paragraph in enumerate(doc.paragraphs)
        if "монтажные ворота" in paragraph.text
    )
    existing_items = [p for p in doc.paragraphs[gate_index + 1 :] if p.text.strip()]

    formatted_items = (
        [f"{idx}. {item}" for idx, item in enumerate(items, start=1)]
        if kind == "import"
        else items
    )

    if existing_items:
        item_paragraph = existing_items[0]
        replace_paragraph_text(item_paragraph, formatted_items[0])
        for extra in existing_items[1:]:
            replace_paragraph_text(extra, "")
    else:
        item_paragraph = doc.add_paragraph()
        item_paragraph.style = gate_paragraph.style
        replace_paragraph_text(item_paragraph, formatted_items[0])
        gate_paragraph._p.addnext(item_paragraph._p)

    for item in formatted_items[1:]:
        p = doc.add_paragraph()
        p.style = item_paragraph.style
        p.add_run(item)
        item_paragraph._p.addnext(p._p)
        item_paragraph = p

    responsible = data.get("responsible")
    if responsible:
        replace_responsible_in_document(doc, responsible)

    for item in formatted_items[1:]:
        p = doc.add_paragraph()
        p.style = item_paragraph.style
        p.add_run(item)
        item_paragraph._p.addnext(p._p)
        item_paragraph = p

    doc.save(str(output_path))


def copy_row_style(ws, source_row: int, target_row: int, max_col: int):
    for col in range(1, max_col + 1):
        src = ws.cell(source_row, col)
        dst = ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
    if ws.row_dimensions[source_row].height:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def make_accreditation_xlsx(people: list[dict], output_path: Path):
    if not ACC_TEMPLATE.exists():
        raise FileNotFoundError(f"Не найден шаблон: {ACC_TEMPLATE}")
    wb = load_workbook(ACC_TEMPLATE)
    ws = wb[wb.sheetnames[0]]
    # The supplied workbook has headers in row 1 and one sample person in row 2.
    # Preserve the header and template formatting, but never copy the sample data.
    max_col = len(ACC_HEADERS)
    for c, header in enumerate(ACC_HEADERS, start=1):
        ws.cell(1, c).value = header
    for row in ws.iter_rows(
        min_row=2, max_row=max(ws.max_row, 2), min_col=1, max_col=max_col
    ):
        for cell in row:
            cell.value = None
    for row_idx, person in enumerate(people, start=2):
        person["Фамилия (на англ.)"] = person.get(
            "Фамилия (на англ.)"
        ) or transliterate_russian(person.get("Фамилия (на рус.)", ""))
        person["Имя (на англ.)"] = person.get(
            "Имя (на англ.)"
        ) or transliterate_russian(person.get("Имя (на рус.)", ""))
        if row_idx > 2:
            copy_row_style(ws, 2, row_idx, max_col)
        for col_idx, header in enumerate(ACC_HEADERS, start=1):
            value = person.get(header, "")
            if header in ("Дата рождения", "Дата проведения работ") and value:
                value = parse_date(value)
                ws.cell(row_idx, col_idx).number_format = "DD.MM.YYYY"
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
    # Ensure passport numbers are text to preserve leading zeroes.
    for r in range(2, len(people) + 2):
        ws.cell(r, 7).number_format = "@"
        ws.cell(r, 8).number_format = "@"
        ws.cell(r, 7).value = str(people[r - 2].get("Серия паспорта", ""))
        ws.cell(r, 8).value = str(people[r - 2].get("Номер паспорта", ""))
    ws.freeze_panes = "A2"
    wb.save(str(output_path))


def load_employee_database() -> dict:
    if EMPLOYEE_DB.exists():
        try:
            data = json.loads(EMPLOYEE_DB.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except Exception:
            log.exception("Failed to read employee database")
    return {}


def save_employee_database(database: dict) -> None:
    EMPLOYEE_DB.write_text(
        json.dumps(database, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def menu():
    return InlineKeyboardMarkup(
        [
            [InlineKeyboardButton("📥 Заявка на ввоз", callback_data="import")],
            [InlineKeyboardButton("📤 Заявка на вывоз", callback_data="export")],
            [
                InlineKeyboardButton(
                    "🪪 Список аккредитации", callback_data="accreditation"
                )
            ],
        ]
    )


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await guard(update):
        return ConversationHandler.END
    context.user_data.clear()
    await update.effective_message.reply_text(
        "Привет! Я помогу подготовить документы по вашим шаблонам.\n\n"
        "Выберите, что нужно создать:",
        reply_markup=menu(),
    )
    return KIND


async def choose_kind(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    kind = query.data
    context.user_data.clear()
    context.user_data["kind"] = kind
    if kind == "accreditation":
        context.user_data["people"] = []
        await query.edit_message_text("Укажите дату проведения работ (ДД.ММ.ГГГГ):")
        return ACC_DATE

    context.user_data["org"] = FIXED_MOVE_DATA["org"]
    context.user_data["gate"] = FIXED_MOVE_DATA["gate"]
    await query.edit_message_text(
        ("Заявка на ввоз." if kind == "import" else "Заявка на вывоз.")
        + "\n\n1/3. Укажите дату (ДД.ММ.ГГГГ):"
    )
    return DATE


async def date_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        parse_date(update.message.text)
    except ValueError as e:
        await update.message.reply_text(str(e))
        return DATE
    context.user_data["date"] = update.message.text.strip()
    await update.message.reply_text(
        "2/2. Что ввозим или вывозим? Можно указать одним текстом или по позициям с новой строки."
    )
    return PURPOSE


async def purpose_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    lines = [
        x.strip().lstrip("•- ").strip()
        for x in update.message.text.splitlines()
        if x.strip()
    ]
    if not lines:
        await update.message.reply_text("Укажите, что именно ввозим или вывозим.")
        return PURPOSE
    context.user_data["purpose"] = "; ".join(lines)
    context.user_data["move_items"] = lines
    await update.message.reply_text(
        "Последний шаг. Кто ответственный от администрации: Поварова Т.В. или Волков А.Г.?"
    )
    return MOVE_RESPONSIBLE


async def move_responsible_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    values = {
        "responsible_povarova": "Поварова Т.В.",
        "responsible_volkov": "Волков А.Г.",
    }
    value = values.get(query.data)
    if not value:
        await query.edit_message_text("Выберите ответственного кнопкой.")
        return MOVE_RESPONSIBLE

    context.user_data["responsible"] = value
    data = context.user_data
    kind = data["kind"]
    action = "Ввоз" if kind == "import" else "Вывоз"
    move_date = parse_date(data["date"]).strftime("%d.%m.%y")
    filename_kind = "Ввоз Пекарня" if kind == "import" else "Вывоз Пекарня"
    path = OUTPUT / f"{filename_kind} {move_date}.docx"
    try:
        make_move_docx(kind, data, data.get("move_items", []), path)
        await update.message.reply_document(
            document=path.open("rb"),
            filename=path.name,
            caption=f"Готово: заявка на {action.lower()}.\nПроверьте реквизиты и согласуйте документ перед отправкой.",
        )
    except Exception:
        log.exception("Failed to create move document")
        await update.message.reply_text(
            "Не получилось сформировать Word-файл. Проверьте шаблон и попробуйте ещё раз."
        )
    await update.message.reply_text("Что делаем дальше?", reply_markup=menu())
    return KIND


async def accreditation_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await guard(update):
        return ConversationHandler.END
    idx = context.user_data["acc_index"]
    value = update.message.text.strip()
    if not value:
        await update.message.reply_text(
            "Поле не должно быть пустым. Введите значение или «-», если оно неприменимо."
        )
        return ACC_FIELDS
    prompt = ACC_PROMPTS[idx]
    if prompt.startswith("Дата ") or prompt.startswith("Дата рождения"):
        try:
            parse_date(value)
        except ValueError as e:
            await update.message.reply_text(str(e))
            return ACC_FIELDS
    if prompt.startswith("Серия паспорта") and not re.fullmatch(r"\d{4}", value):
        await update.message.reply_text("Серия паспорта должна содержать 4 цифры.")
        return ACC_FIELDS
    if prompt.startswith("Номер паспорта") and not re.fullmatch(r"\d{6}", value):
        await update.message.reply_text("Номер паспорта должен содержать 6 цифр.")
        return ACC_FIELDS
    person = context.user_data.setdefault("current_person", {})
    field_names = [
        "Фамилия (на рус.)",
        "Имя (на рус.)",
        "Отчество (на рус.)",
        "Дата рождения",
        "Серия паспорта",
        "Номер паспорта",
        "Должность",
    ]
    person[field_names[idx]] = value

    if idx == 0:
        person["Фамилия (на англ.)"] = transliterate_russian(value)
    if idx == 1:
        person["Имя (на англ.)"] = transliterate_russian(value)

    for key, fixed_value in FIXED_ACC_DATA.items():
        person[key] = fixed_value
    if "accreditation_date" in context.user_data:
        person["Дата проведения работ"] = context.user_data["accreditation_date"]
    if "responsible" in context.user_data:
        person["Ответственное лицо от Дирекции"] = context.user_data["responsible"]

    idx += 1
    context.user_data["acc_index"] = idx
    if idx < len(ACC_PROMPTS):
        await update.message.reply_text(f"{idx+1}/7. {ACC_PROMPTS[idx]}")
        return ACC_FIELDS
    person = context.user_data.pop("current_person")
    key = employee_key(person)
    if key and key != "-":
        database = load_employee_database()
        database[key] = person
        save_employee_database(database)
    context.user_data["people"].append(person)
    await update.message.reply_text(
        f"Данные сотрудника добавлены. Всего в списке: {len(context.user_data['people'])}.",
        reply_markup=InlineKeyboardMarkup(
            [
                [
                    InlineKeyboardButton(
                        "➕ Добавить ещё сотрудника", callback_data="acc_add"
                    )
                ],
                [
                    InlineKeyboardButton(
                        "📄 Сформировать Excel", callback_data="acc_done"
                    )
                ],
                [InlineKeyboardButton("Отмена", callback_data="cancel")],
            ]
        ),
    )
    return ACC_NEXT


async def accreditation_next(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if query.data == "acc_add":
        database = import_employee_examples()
        grouped = {}
        for person in database.values():
            role = person.get("Должность", "Без должности")
            grouped.setdefault(role, []).append(person)

        buttons = []
        for role in sorted(grouped):
            for person in sorted(grouped[role], key=lambda p: p["Фамилия (на рус.)"]):
                name = f'{person["Фамилия (на рус.)"]} {person["Имя (на рус.)"]}'
                key = employee_key(person)
                buttons.append(
                    [
                        InlineKeyboardButton(
                            f"{role}: {name}", callback_data=f"emp_select:{key}"
                        )
                    ]
                )
        buttons.append(
            [
                InlineKeyboardButton(
                    "➕ Ввести нового сотрудника", callback_data="emp_new"
                )
            ]
        )
        context.user_data["employee_database"] = database
        await query.edit_message_text(
            "Выберите следующего сотрудника:",
            reply_markup=InlineKeyboardMarkup(buttons),
        )
        return EMPLOYEE_SELECT
    if query.data == "acc_done":
        people = context.user_data.get("people", [])
        if not people:
            await query.edit_message_text(
                "Список пуст. Начните заново командой /start."
            )
            return ConversationHandler.END
        first_person = people[0]
        acc_date = parse_date(first_person["Дата проведения работ"]).strftime(
            "%d.%m.%y"
        )
        surname = safe_filename(first_person["Фамилия (на рус.)"])
        path = OUTPUT / f"Список аккредитации {surname} {acc_date}.xlsx"
        try:
            make_accreditation_xlsx(people, path)
            await query.edit_message_text(f"Формирую файл на {len(people)} чел.")
            await context.bot.send_document(
                chat_id=query.message.chat_id,
                document=path.open("rb"),
                filename=path.name,
                caption="Готовый список аккредитации. Перед отправкой проверьте паспортные данные.",
            )
        except Exception:
            log.exception("Failed to create accreditation workbook")
            await query.message.reply_text(
                "Не получилось сформировать Excel. Проверьте шаблон и попробуйте ещё раз."
            )
        await query.message.reply_text("Что делаем дальше?", reply_markup=menu())
        return KIND
    await query.edit_message_text(
        "Действие отменено. Для нового документа нажмите /start."
    )
    return ConversationHandler.END


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.effective_message.reply_text(
        "Отменено. Чтобы начать заново, нажмите /start."
    )
    return ConversationHandler.END


async def myid_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    await update.effective_message.reply_text(
        f"Ваш Telegram ID: {user.id if user else 'не определён'}\\n"
        "Добавьте этот номер в ALLOWED_USER_IDS в файле .env."
    )


async def help_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(
        "Команды:\n/start — создать документ\n/cancel — отменить заполнение\n\n"
        "Бот формирует Word для ввоза/вывоза и Excel для аккредитации."
    )


def replace_responsible_in_document(doc, responsible: str):
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if "Поварова" in paragraph.text:
                        replace_paragraph_text(paragraph, responsible)


def employee_key(person: dict) -> str:
    return (
        f"{person.get('Серия паспорта', '')}-{person.get('Номер паспорта', '')}".strip(
            "-"
        )
    )


def import_employee_examples() -> dict:
    database = load_employee_database()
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
                        else transliterate_russian(
                            str(row[2]).strip() if row[2] else ""
                        )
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
                        else FIXED_ACC_DATA["Название организации"]
                    ),
                    "Должность": str(row[9]).strip() if row[9] else "Без должности",
                }
                key = employee_key(person)
                if key and key != "-":
                    database[key] = person
        except Exception:
            log.exception("Failed to import employee example: %s", path)
    save_employee_database(database)
    return database


async def employee_select_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    database = context.user_data.get("employee_database", load_employee_database())

    if query.data == "emp_new":
        context.user_data["acc_index"] = 0
        await query.edit_message_text("Введите фамилию нового сотрудника:")
        return ACC_FIELDS

    if query.data == "emp_delete":
        buttons = []
        for key, person in sorted(
            database.items(), key=lambda item: item[1]["Фамилия (на рус.)"]
        ):
            name = f'{person["Фамилия (на рус.)"]} {person["Имя (на рус.)"]}'
            role = person.get("Должность", "Без должности")
            buttons.append(
                [
                    InlineKeyboardButton(
                        f"Удалить {role}: {name}", callback_data=f"emp_remove:{key}"
                    )
                ]
            )
        await query.edit_message_text(
            "Выберите сотрудника для удаления:",
            reply_markup=InlineKeyboardMarkup(buttons),
        )
        return EMPLOYEE_SELECT

    if query.data.startswith("emp_remove:"):
        key = query.data.split(":", 1)[1]
        database.pop(key, None)
        save_employee_database(database)
        await query.edit_message_text(
            "Сотрудник удалён из базы. Отправьте /start, чтобы обновить список."
        )
        return ConversationHandler.END

    if query.data.startswith("emp_select:"):
        key = query.data.split(":", 1)[1]
        person = database.get(key)
        if person:
            person = dict(person)
            person["Дата проведения работ"] = context.user_data["аккредитация_дата"]
            person["Ответственное лицо от Дирекции"] = context.user_data["responsible"]
            people = context.user_data.setdefault("people", [])
            if person not in people:
                people.append(person)
            await query.edit_message_text(
                f"Добавлен сотрудник: {person['Фамилия (на рус.)']} {person['Имя (на рус.)']}.",
                reply_markup=InlineKeyboardMarkup(
                    [
                        [
                            InlineKeyboardButton(
                                "➕ Выбрать ещё", callback_data="acc_select_more"
                            )
                        ],
                        [
                            InlineKeyboardButton(
                                "📄 Сформировать Excel", callback_data="acc_done"
                            )
                        ],
                        [InlineKeyboardButton("Отмена", callback_data="cancel")],
                    ]
                ),
            )
            return ACC_NEXT

    if query.data.startswith("emp_role:"):
        role = query.data.split(":", 1)[1]
        selected = [
            person
            for person in database.values()
            if person.get("Должность", "Без должности") == role
        ]
        for person in selected:
            person = dict(person)
            person["Дата проведения работ"] = context.user_data["аккредитация_дата"]
            person["Ответственное лицо от Дирекции"] = context.user_data["responsible"]
            context.user_data["people"] = context.user_data.get("people", [])
            if person not in context.user_data["people"]:
                context.user_data["people"].append(person)
        context.user_data["employee_database"] = database
        await query.edit_message_text(
            f"Добавлено сотрудников по должности «{role}»: {len(selected)}.",
            reply_markup=InlineKeyboardMarkup(
                [
                    [
                        InlineKeyboardButton(
                            "📄 Сформировать Excel", callback_data="acc_done"
                        )
                    ],
                    [
                        InlineKeyboardButton(
                            "➕ Выбрать ещё", callback_data="acc_select_more"
                        )
                    ],
                    [InlineKeyboardButton("Отмена", callback_data="cancel")],
                ]
            ),
        )
        return ACC_NEXT
    await query.edit_message_text("Не удалось выбрать сотрудника. Повторите /start.")
    return ConversationHandler.END


async def acc_responsible_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    values = {"acc_povarova": "Поварова Т.В.", "acc_volkov": "Волков А.Г."}
    responsible = values.get(query.data)
    if not responsible:
        await query.edit_message_text("Выберите ответственного кнопкой.")
        return ACC_RESPONSIBLE

    context.user_data["responsible"] = responsible
    database = import_employee_examples()
    if not database:
        await query.edit_message_text(
            "База сотрудников пуста. Введите фамилию нового сотрудника:"
        )
        context.user_data["acc_index"] = 0
        return ACC_FIELDS

    grouped = {}
    for person in database.values():
        role = person.get("Должность", "Без должности")
        grouped.setdefault(role, []).append(person)

    buttons = []
    for role in sorted(grouped):
        buttons.append(
            [InlineKeyboardButton(f"Все — {role}", callback_data=f"emp_role:{role}")]
        )
        for person in sorted(grouped[role], key=lambda p: p["Фамилия (на рус.)"]):
            name = f'{person["Фамилия (на рус.)"]} {person["Имя (на рус.)"]}'
            key = employee_key(person)
            buttons.append(
                [InlineKeyboardButton(f"{name}", callback_data=f"emp_select:{key}")]
            )
    buttons.append(
        [InlineKeyboardButton("➕ Ввести нового сотрудника", callback_data="emp_new")]
    )
    buttons.append(
        [
            InlineKeyboardButton(
                "🗑 Удалить сотрудника из базы", callback_data="emp_delete"
            )
        ]
    )

    context.user_data["employee_database"] = database
    await query.edit_message_text(
        "Выберите сотрудников:",
        reply_markup=InlineKeyboardMarkup(buttons),
    )
    return EMPLOYEE_SELECT


async def acc_date_step(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        parse_date(update.message.text)
    except ValueError as e:
        await update.message.reply_text(str(e))
        return ACC_DATE

    context.user_data["accreditation_date"] = update.message.text.strip()
    await update.message.reply_text(
        "Кто ответственный от администрации?",
        reply_markup=InlineKeyboardMarkup(
            [
                [
                    InlineKeyboardButton(
                        "Поварова Т.В.", callback_data="responsible_povarova"
                    )
                ],
                [
                    InlineKeyboardButton(
                        "Волков А.Г.", callback_data="responsible_volkov"
                    )
                ],
            ]
        ),
    )
    return MOVE_RESPONSIBLE


async def show_employee_selection(query, context):
    database = import_employee_examples()
    grouped = {}
    for person in database.values():
        role = person.get("Должность", "Без должности")
        grouped.setdefault(role, []).append(person)

    buttons = []
    for role in sorted(grouped):
        buttons.append(
            [InlineKeyboardButton(f"Все — {role}", callback_data=f"emp_role:{role}")]
        )
        for person in sorted(grouped[role], key=lambda p: p["Фамилия (на рус.)"]):
            name = f'{person["Фамилия (на рус.)"]} {person["Имя (на рус.)"]}'
            key = employee_key(person)
            buttons.append(
                [InlineKeyboardButton(name, callback_data=f"emp_select:{key}")]
            )
    buttons.append(
        [InlineKeyboardButton("➕ Ввести нового сотрудника", callback_data="emp_new")]
    )
    context.user_data["employee_database"] = database
    await query.edit_message_text(
        "Выберите ещё сотрудника:", reply_markup=InlineKeyboardMarkup(buttons)
    )
    return EMPLOYEE_SELECT


def main():
    if not TOKEN:
        raise SystemExit(
            "Не задан BOT_TOKEN. Создайте бота через @BotFather и укажите токен в файле .env."
        )
    app = Application.builder().token(TOKEN).build()
    conv = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            KIND: [
                CallbackQueryHandler(
                    choose_kind, pattern=r"^(import|export|accreditation)$"
                )
            ],
            DATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, date_step)],
            PURPOSE: [MessageHandler(filters.TEXT & ~filters.COMMAND, purpose_step)],
            MOVE_RESPONSIBLE: [
                CallbackQueryHandler(
                    move_responsible_step,
                    pattern=r"^responsible_(povarova|volkov)$",
                )
            ],
            ACC_FIELDS: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, accreditation_step)
            ],
            ACC_NEXT: [
                CallbackQueryHandler(
                    accreditation_next,
                    pattern=r"^(acc_add|acc_done|acc_select_more|cancel)$",
                )
            ],
            EMPLOYEE_SELECT: [
                CallbackQueryHandler(
                    employee_select_step,
                    pattern=r"^(emp_select:.+|emp_role:.+|emp_remove:.+|emp_new|emp_delete)$",
                )
            ],
            ACC_RESPONSIBLE: [
                CallbackQueryHandler(
                    acc_responsible_step,
                    pattern=r"^acc_(povarova|volkov)$",
                )
            ],
            ACC_DATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, acc_date_step)],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
        allow_reentry=True,
    )
    app.add_handler(conv)
    app.add_handler(CommandHandler("help", help_cmd))
    app.add_handler(CommandHandler("myid", myid_cmd))
    log.info("Bot started")
    try:
        asyncio.get_running_loop()
    except RuntimeError:
        asyncio.set_event_loop(asyncio.new_event_loop())
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
