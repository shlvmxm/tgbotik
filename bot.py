# bot.py — единый файл (aiogram 3.x) - ВЕРСИЯ С ЛОГИРОВАНИЕМ В ФАЙЛ (ПОЛНАЯ)
# ----------------------------------
# - Логи собираются в файл bot_logs.log в течение дня.
# - В 21:00 МСК файл с логами отправляется в чат и очищается.
# - Весь остальной функционал полностью сохранен.
# ----------------------------------

import asyncio
import logging
import logging.handlers  # <<< ИЗМЕНЕНИЕ
import sqlite3
import datetime as dt
from zoneinfo import ZoneInfo
import os
import glob

from aiogram import Bot, Dispatcher, F, Router
from aiogram.types import Message, ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove, InlineKeyboardMarkup, \
    InlineKeyboardButton, CallbackQuery, FSInputFile
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.fsm.storage.base import StorageKey
from aiogram.exceptions import TelegramBadRequest

from apscheduler.schedulers.asyncio import AsyncIOScheduler
from openpyxl import Workbook
from openpyxl.styles import PatternFill

# ================= НАСТРОЙКИ =================

TEST_MODE = False  # False для боевого режима
TOKEN = "8351370670:AAFj8Ai6Fg2HqsrRqON30L9uBEp-NQDgEUk" # ВАШ ТОКЕН
GROUP_ID = -4859935586  # id группы, куда слать отчёты и уведомления о низких оценках
LOG_CHAT_ID = -4849321499  # id чата для детального логирования (можно отдельный чат)

TZ = ZoneInfo("Europe/Moscow")

DB_PATH = "data.db"
LOG_FILE = "bot_logs.log" # <<< ИЗМЕНЕНИЕ

bot = Bot(token=TOKEN)
dp = Dispatcher(storage=MemoryStorage())
router = Router()
dp.include_router(router)

# Глобальные переменные для отслеживания состояния напоминаний
reminder_count = {}  # {user_id: count}


# <<< ИЗМЕНЕНИЕ: Старая функция send_log удалена, добавлена новая система логирования >>>
def setup_logging():
    """Настройка логирования в файл и консоль."""
    log_format = "%(asctime)s - %(levelname)s - %(name)s - %(message)s"
    
    root_logger = logging.getLogger()
    root_logger.setLevel(logging.INFO)

    # Предотвращаем добавление дублирующих обработчиков
    if root_logger.hasHandlers():
        root_logger.handlers.clear()

    # Обработчик для записи в файл
    file_handler = logging.handlers.RotatingFileHandler(
        LOG_FILE, maxBytes=5 * 1024 * 1024, backupCount=2, encoding='utf-8'
    )
    file_handler.setFormatter(logging.Formatter(log_format))
    root_logger.addHandler(file_handler)

    # Обработчик для вывода в консоль
    console_handler = logging.StreamHandler()
    console_handler.setFormatter(logging.Formatter(log_format))
    root_logger.addHandler(console_handler)

async def send_and_clear_logs():
    """Отправляет файл логов в чат и очищает его."""
    if not os.path.exists(LOG_FILE) or os.path.getsize(LOG_FILE) == 0:
        logging.info("Файл логов пуст или не существует. Пропускаем отправку.")
        return

    try:
        document = FSInputFile(LOG_FILE, filename=f"logs_{dt.datetime.now(TZ).strftime('%Y-%m-%d')}.txt")
        await bot.send_document(LOG_CHAT_ID, document, caption="Суточные логи бота")
        logging.info(f"Файл логов успешно отправлен в чат {LOG_CHAT_ID}.")
        
        # Очищаем файл после отправки
        with open(LOG_FILE, 'w') as f:
            f.truncate(0)
        logging.info("Файл логов очищен.")

    except TelegramBadRequest as e:
        logging.error(f"Ошибка Telegram при отправке логов: {e}")
        try:
            await bot.send_message(LOG_CHAT_ID, f"Не удалось отправить файл логов. Ошибка: {e}")
        except Exception as inner_e:
            logging.error(f"Не удалось даже отправить сообщение об ошибке логов: {inner_e}")
    except Exception as e:
        logging.error(f"Непредвиденная ошибка при отправке и очистке логов: {e}", exc_info=True)
        try:
            await bot.send_message(LOG_CHAT_ID, f"Критическая ошибка при работе с логами: {e}")
        except Exception as inner_e:
            logging.error(f"Не удалось даже отправить сообщение о критической ошибке логов: {inner_e}")
# <<< КОНЕЦ БЛОКА ИЗМЕНЕНИЙ >>>

def cleanup_old_reports():
    """Удаление старых отчетов, оставляем только 2 последних"""
    try:
        reports = glob.glob("Отчет_*.xlsx")
        reports.sort(key=os.path.getctime, reverse=True)  # Сортируем по дате создания

        if len(reports) > 2:
            for old_report in reports[2:]:  # Удаляем все кроме 2 последних
                os.remove(old_report)
                logging.info(f"Удален старый отчет: {old_report}")

        logging.info(f"Очистка отчетов завершена. Осталось файлов: {min(len(reports), 2)}")
    except Exception as e:
        logging.error(f"Ошибка при очистке старых отчетов: {e}")


# ------------------ БАЗА ------------------
def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tg_id INTEGER UNIQUE,
            username TEXT,
            company TEXT,
            registered_at TEXT,
            reminder_count INTEGER DEFAULT 0
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS surveys (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER,
            q1 INTEGER,
            q2 INTEGER,
            q3 INTEGER,
            q4 TEXT,
            comment TEXT,
            created_at TEXT
        )
    """)
    conn.commit()
    conn.close()


def user_exists(tg_id: int) -> bool:
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT id FROM users WHERE tg_id=?", (tg_id,))
    row = cur.fetchone()
    conn.close()
    return row is not None


def user_has_survey_this_cycle(tg_id: int) -> bool:
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT s.id FROM surveys s JOIN users u ON u.id=s.user_id WHERE u.tg_id=?", (tg_id,))
    row = cur.fetchone()
    conn.close()
    return row is not None


def pending_user_ids() -> list[int]:
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        SELECT u.tg_id
        FROM users u
        LEFT JOIN surveys s ON s.user_id = u.id
        WHERE s.id IS NULL
    """)
    ids = [r[0] for r in cur.fetchall()]
    conn.close()
    return ids


def reset_reminder_counts():
    """Сброс счетчиков напоминаний для нового цикла"""
    global reminder_count
    reminder_count.clear()
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("UPDATE users SET reminder_count = 0")
    conn.commit()
    conn.close()
    logging.info("Счетчики напоминаний сброшены")


async def delete_nonresponders():
    """Удаление пользователей без ответов и отправка уведомления"""
    nonresponders = pending_user_ids()
    if not nonresponders:
        logging.info("Нет пользователей для удаления")
        return

    # Отправляем уведомление удаляемым пользователям
    for uid in nonresponders:
        try:
            await bot.send_message(
                uid,
                "К сожалению, вы не прошли опрос и были удалены из системы.\n"
                "Чтобы начать заново, отправьте команду /start"
            )
            logging.info(f"Уведомление об удалении отправлено пользователю {uid}")
        except Exception as e:
            logging.warning(f"Не удалось отправить уведомление пользователю {uid}: {e}")

    # Удаляем из базы
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        DELETE FROM users
        WHERE id IN (
            SELECT u.id
            FROM users u
            LEFT JOIN surveys s ON s.user_id = u.id
            WHERE s.id IS NULL
        )
    """)
    deleted_count = cur.rowcount
    conn.commit()
    conn.close()

    # Очищаем счетчики
    global reminder_count
    for uid in nonresponders:
        reminder_count.pop(uid, None)

    logging.info(f"Удалено {deleted_count} пользователей, не прошедших опрос")


def clear_surveys():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("DELETE FROM surveys")
    conn.commit()
    conn.close()
    reset_reminder_counts()  # Сброс счетчиков при очистке
    logging.info("Таблица surveys очищена, счетчики напоминаний сброшены")


# ---------------- EXCEL ----------------
def export_excel() -> str | None:
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        SELECT u.username,u.company,s.q1,s.q2,s.q3,s.q4,s.comment,s.created_at
        FROM surveys s
        JOIN users u ON u.id = s.user_id
        ORDER BY s.created_at ASC
    """)
    rows = cur.fetchall()
    conn.close()

    if not rows:
        logging.info("Нет данных для создания отчёта")
        return None

    wb = Workbook()
    ws = wb.active
    ws.title = "Survey"
    ws.append(["username", "company", "q1", "q2", "q3", "q4", "comment", "created_at"])

    bad_fill = PatternFill(start_color="FFB3B3", end_color="FFB3B3", fill_type="solid")

    for row in rows:
        ws.append(row)
        r = ws.max_row
        for col in (3, 4, 5):
            cell = ws.cell(row=r, column=col)
            try:
                if int(cell.value) <= 3:
                    cell.fill = bad_fill
            except Exception:
                pass

    filename = f"Отчет_{dt.datetime.now(TZ).strftime('%d.%m.%Y_%H-%M')}.xlsx"
    wb.save(filename)
    logging.info(f"Отчёт сохранён: {filename}")
    return filename


async def send_report():
    try:
        # Очищаем старые отчеты перед созданием нового
        cleanup_old_reports()

        file = export_excel()
        if file:
            document = FSInputFile(file)
            await bot.send_document(GROUP_ID, document)

            # Подсчитываем статистику для лога
            conn = sqlite3.connect(DB_PATH)
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) FROM surveys")
            total_surveys = cur.fetchone()[0]
            cur.execute("SELECT COUNT(*) FROM surveys WHERE q1 <= 3 OR q2 <= 3 OR q3 <= 3")
            low_ratings = cur.fetchone()[0]
            cur.execute("SELECT AVG(q1), AVG(q2), AVG(q3) FROM surveys")
            averages = cur.fetchone()
            conn.close()

            avg_text = f"Средние оценки: {averages[0]:.1f}/{averages[1]:.1f}/{averages[2]:.1f}" if averages[
                0] else "Нет данных"
            
            # <<< ИЗМЕНЕНИЕ: Заменено на logging.info >>>
            logging.info(f"📊 ОТЧЕТ ОТПРАВЛЕН | Файл: {file} | Всего ответов: {total_surveys} | Низких оценок: {low_ratings} | {avg_text}")

        else:
            await bot.send_message(GROUP_ID, "📊 Отчет за неделю: данных нет (никто не прошел опрос)")
            # <<< ИЗМЕНЕНИЕ: Заменено на logging.info >>>
            logging.info("Отчет пустой - нет завершенных опросов. Отправлено уведомление.")
    except Exception as e:
        # <<< ИЗМЕНЕНИЕ: Заменено на logging.error >>>
        logging.error(f"❌ ОШИБКА при отправке отчета: {e}", exc_info=True)
        await bot.send_message(GROUP_ID, f"Произошла ошибка при отправке отчета: {e}")


# ---------------- FSM ----------------
class Form(StatesGroup):
    company = State()
    q1 = State()
    q2 = State()
    q3 = State()
    q4 = State()
    comment = State()


# ---------------- UI ----------------
def rating_keyboard() -> InlineKeyboardMarkup:
    buttons = []
    for i in range(1, 6):
        stars = "⭐" * i
        buttons.append([InlineKeyboardButton(text=f"{i} {stars}", callback_data=f"rating_{i}")])
    return InlineKeyboardMarkup(inline_keyboard=buttons)


def yesno_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Да", callback_data="answer_да")],
        [InlineKeyboardButton(text="❌ Нет", callback_data="answer_нет")],
        [InlineKeyboardButton(text="🤔 Пока не решил", callback_data="answer_пока не решил")]
    ])


# ---------------- HANDLERS ----------------
@router.message(F.text == "/start")
async def cmd_start(message: Message, state: FSMContext):
    # <<< ИЗМЕНЕНИЕ: Заменено на logging.info >>>
    logging.info(
        f"👤 Команда /start от пользователя @{message.from_user.username or 'NoUsername'} (ID: {message.from_user.id})")

    # Проверяем, есть ли пользователь в базе
    if user_exists(message.from_user.id):
        # Проверяем, прошел ли опрос в текущем цикле
        if user_has_survey_this_cycle(message.from_user.id):
            await message.answer(
                "Ты уже зарегистрирован и прошел опрос в текущем цикле, друг! 😎 Ожидай новый опрос по расписанию.")
            logging.info(f"✅ Пользователь {message.from_user.id} уже прошел опрос в текущем цикле")
        else:
            await message.answer("Ты уже зарегистрирован, друг! 😎 Ожидай опрос по расписанию.")
            logging.info(f"✅ Пользователь {message.from_user.id} зарегистрирован, ожидает опрос")
        return

    await message.answer(
        "Добрый день! 👋\n\nБлагодарю вас за сотрудничество с TOP-MANAGER.\nЭтот бот поможет мне регулярно улучшать сервис. Каждую пятницу вы будете получать опрос для оценки нашей команды по 5-балльной шкале ⭐ и можете оставить комментарий.")
    await asyncio.sleep(5)
    await message.answer(
        "Для того чтобы оценки были учтены именно по вашему проекту, напишите, пожалуйста, наименование организации или ИП.")
    await state.set_state(Form.company)
    logging.info(f"📝 Начата регистрация для пользователя {message.from_user.id}")


@router.message(Form.company)
async def save_company(message: Message, state: FSMContext):
    company_name = message.text.strip()
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute(
        "INSERT OR IGNORE INTO users (tg_id, username, company, registered_at, reminder_count) VALUES (?,?,?,?,?)",
        (message.from_user.id, message.from_user.username or "", company_name, dt.datetime.now(TZ).isoformat(), 0))
    conn.commit()
    conn.close()
    await state.clear()
    await message.answer("Спасибо за регистрацию! ✅")

    # <<< ИЗМЕНЕНИЕ: Заменено на logging.info >>>
    logging.info(
        f"✅ НОВАЯ РЕГИСТРАЦИЯ | Пользователь: @{message.from_user.username or 'NoUsername'} (ID: {message.from_user.id}) | Компания: {company_name}")

    # Автоматически запускаем опрос сразу после регистрации
    await asyncio.sleep(2)
    await message.answer("Пройдите опрос и оцените нашу работу по 5-ти балльной шкале.")
    await start_survey_for_user(message.from_user.id)
    logging.info(f"Опрос автоматически запущен для нового пользователя {message.from_user.id}")


def _validate_rating(text: str) -> int | None:
    if text and text.isdigit():
        v = int(text)
        if 1 <= v <= 5:
            return v
    return None


# Добавляем обработчик для inline кнопок рейтинга
@router.callback_query(F.data.startswith("rating_"))
async def handle_rating_callback(callback: CallbackQuery, state: FSMContext):
    await callback.answer()
    rating = int(callback.data.split("_")[1])

    # Определяем текущий вопрос по состоянию
    current_state = await state.get_state()

    # Функция для отправки уведомления с полной информацией о пользователе
    async def send_low_rating_alert(param_name: str):
        if rating <= 3:
            try:
                # Получаем данные пользователя из базы
                conn = sqlite3.connect(DB_PATH)
                cur = conn.cursor()
                cur.execute("SELECT company FROM users WHERE tg_id=?", (callback.from_user.id,))
                row = cur.fetchone()
                conn.close()

                company = row[0] if row else "Не указано"
                username = callback.from_user.username or "Нет username"
                user_display = f"@{username}" if callback.from_user.username else f"ID: {callback.from_user.id}"

                alert_text = f"⚠️ НИЗКАЯ ОЦЕНКА!\n👤 {user_display}\n🏢 Компания: {company}\n📊 Оценка: {rating}/5 по параметру «{param_name}»"

                await bot.send_message(GROUP_ID, alert_text)
                logging.info(f"Отправлено уведомление о низкой оценке: {username} ({company}) - {rating}/5")
            except Exception as e:
                logging.warning(
                    f"Не удалось отправить уведомление в группу о низкой оценке от {callback.from_user.id}: {e}")

    if current_state == Form.q1:
        await state.update_data(q1=rating)
        await send_low_rating_alert("Коммуникация и Доступность")
        await callback.message.edit_text(
            "2/5. Оцените работу менеджера по параметру «Погруженность в ваш проект» (1–5):",
            reply_markup=rating_keyboard())
        await state.set_state(Form.q2)

    elif current_state == Form.q2:
        await state.update_data(q2=rating)
        await send_low_rating_alert("Погруженность в проект")
        await callback.message.edit_text(
            "3/5. Оцените работу менеджера по параметру «Инициативность и вовлеченность» (1–5):",
            reply_markup=rating_keyboard())
        await state.set_state(Form.q3)

    elif current_state == Form.q3:
        await state.update_data(q3=rating)
        await send_low_rating_alert("Инициативность и вовлеченность")
        await callback.message.edit_text("4/5. Хотели бы вы продолжить сотрудничество с нами на следующий месяц?",
                                         reply_markup=yesno_keyboard())
        await state.set_state(Form.q4)


@router.callback_query(F.data.startswith("answer_"))
async def handle_yesno_callback(callback: CallbackQuery, state: FSMContext):
    await callback.answer()
    answer = callback.data.split("_", 1)[1]
    await state.update_data(q4=answer)
    await callback.message.edit_text(
        "5/5. Что, по вашему мнению, можно улучшить? Что вам нравится при работе с нами?\n\n💬 Напишите ваш комментарий:")
    await state.set_state(Form.comment)


@router.message(Form.q4)
async def handle_q4(message: Message, state: FSMContext):
    # Этот обработчик нужен только если пользователь напишет текст вместо нажатия кнопки
    await message.answer("Пожалуйста, выберите ответ с помощью кнопок выше ☝️")


@router.message(Form.comment)
async def handle_comment(message: Message, state: FSMContext):
    data = await state.get_data()
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("SELECT id, company FROM users WHERE tg_id=?", (message.from_user.id,))
    row = cur.fetchone()
    if not row:
        # Эта логика на случай, если пользователь как-то дошел сюда без регистрации (маловероятно)
        cur.execute("INSERT INTO users (tg_id,username,company,registered_at,reminder_count) VALUES (?,?,?,?,?)",
                    (message.from_user.id, message.from_user.username or "", "", dt.datetime.now(TZ).isoformat(), 0))
        conn.commit()
        cur.execute("SELECT id, company FROM users WHERE tg_id=?", (message.from_user.id,))
        row = cur.fetchone()

    user_id_db, company = row[0], row[1]
    comment = message.text.strip()

    cur.execute("INSERT INTO surveys (user_id,q1,q2,q3,q4,comment,created_at) VALUES (?,?,?,?,?,?,?)",
                (user_id_db, data['q1'], data['q2'], data['q3'], data['q4'], comment, dt.datetime.now(TZ).isoformat()))

    # Сбрасываем счетчик напоминаний после успешного завершения опроса
    cur.execute("UPDATE users SET reminder_count = 0 WHERE tg_id = ?", (message.from_user.id,))
    conn.commit()
    conn.close()

    # Очищаем из глобального счетчика
    global reminder_count
    reminder_count.pop(message.from_user.id, None)

    # <<< ИЗМЕНЕНИЕ: Заменено на logging.info >>>
    username = message.from_user.username or "NoUsername"
    log_text = (f"✅ ОПРОС ЗАВЕРШЕН | Пользователь: @{username} (ID: {message.from_user.id}) | "
                f"Компания: {company} | Оценки: {data['q1']}/{data['q2']}/{data['q3']} | "
                f"Продолжение: {data['q4']} | Комментарий: {comment[:100]}")
    logging.info(log_text)
    
    await state.clear()
    await message.answer("Спасибо! Ваши ответы сохранены 🙏")


# ---------------- РАССЫЛКИ ----------------
async def start_survey_for_user(uid: int):
    storage_key = StorageKey(bot_id=bot.id, chat_id=uid, user_id=uid)
    state = FSMContext(storage=dp.storage, key=storage_key)
    await state.clear()
    await state.set_state(Form.q1)
    try:
        await bot.send_message(uid, "1/5. Оцените работу менеджера по параметру «Коммуникация и Доступность» (1–5):",
                               reply_markup=rating_keyboard())
        logging.info(f"Опрос начат для user_id={uid}")
    except Exception as e:
        logging.warning(f"Не удалось начать опрос для {uid}: {e}")


async def send_survey_invites():
    ids = pending_user_ids()
    if not ids:
        logging.info("Нет пользователей для отправки приглашений")
        return
    logging.info(f"Начинаю рассылку приглашений на опрос для {len(ids)} пользователей.")
    for uid in ids:
        try:
            await bot.send_message(uid, "⭐ Пятничный короткий опрос — оцените нашу работу и оставьте комментарий.")
            await asyncio.sleep(1) # Небольшая задержка, чтобы не попасть под антиспам
            await start_survey_for_user(uid)
        except Exception as e:
            logging.warning(f"Не удалось отправить приглашение {uid}: {e}")


async def send_reminder(text: str):
    global reminder_count
    ids = pending_user_ids()
    if not ids:
        logging.info("Нет пользователей для отправки напоминаний")
        return
    
    logging.info(f"Начинаю рассылку напоминаний для {len(ids)} пользователей.")
    for uid in ids:
        # Увеличиваем счетчик напоминаний
        current_count = reminder_count.get(uid, 0) + 1
        reminder_count[uid] = current_count

        # Обновляем в базе
        conn = sqlite3.connect(DB_PATH)
        cur = conn.cursor()
        cur.execute("UPDATE users SET reminder_count = ? WHERE tg_id = ?", (current_count, uid))
        conn.commit()
        conn.close()

        try:
            await bot.send_message(uid, text)
            await start_survey_for_user(uid)
            logging.info(f"Напоминание {current_count} отправлено для user_id={uid}")
        except Exception as e:
            logging.warning(f"Ошибка отправки напоминания пользователю {uid}: {e}")


# ---------------- ПЛАНИРОВЩИК ----------------
async def setup_scheduler():
    scheduler = AsyncIOScheduler(timezone=TZ)
    now = dt.datetime.now(TZ)
    if TEST_MODE:
        # Ускоренные интервалы для отладки
        logging.warning("🧪 ТЕСТОВЫЙ РЕЖИМ: ускоренные интервалы")

        scheduler.add_job(send_report, "interval", seconds=300, next_run_time=now + dt.timedelta(seconds=60), id="send_report")
        scheduler.add_job(clear_surveys, "interval", seconds=300, next_run_time=now + dt.timedelta(seconds=65), id="clear_surveys")
        scheduler.add_job(send_survey_invites, "interval", seconds=300, next_run_time=now + dt.timedelta(seconds=70), id="send_invites")
        scheduler.add_job(send_reminder, "interval", seconds=300, args=["🔔 Напоминание 1."], next_run_time=now + dt.timedelta(seconds=130), id="reminder1")
        scheduler.add_job(send_reminder, "interval", seconds=300, args=["🔔 Напоминание 2."], next_run_time=now + dt.timedelta(seconds=190), id="reminder2")
        scheduler.add_job(send_reminder, "interval", seconds=300, args=["🔔 Напоминание 3."], next_run_time=now + dt.timedelta(seconds=250), id="reminder3")
        scheduler.add_job(delete_nonresponders, "interval", seconds=300, next_run_time=now + dt.timedelta(seconds=280), id="delete_users")
        # <<< ИЗМЕНЕНИЕ: Отправка логов в тестовом режиме >>>
        scheduler.add_job(send_and_clear_logs, "interval", seconds=300, next_run_time=now + dt.timedelta(seconds=290), id="send_logs_test")

    else:
        # --- ПРОДУКТИВНЫЙ РЕЖИМ ---
        scheduler.add_job(send_report, "cron", day_of_week="fri", hour=16, minute=0, id="send_report")
        scheduler.add_job(clear_surveys, "cron", day_of_week="fri", hour=16, minute=5, id="clear_surveys")
        scheduler.add_job(send_survey_invites, "cron", day_of_week="fri", hour=17, minute=0, id="send_invites")
        scheduler.add_job(send_reminder, "cron", day_of_week="fri", hour=21, minute=0,
                          args=["Небольшое напоминание 😊 Пожалуйста, оцените работу TOP-MANAGER за неделю (1–5)."],
                          id="reminder1")
        scheduler.add_job(send_reminder, "cron", day_of_week="sat", hour=10, minute=0, args=[
            "Доброе утро! Напоминаем про короткую оценку за эту неделю ⭐ Ваш отзыв влияет на приоритет задач."],
                          id="reminder2")
        scheduler.add_job(send_reminder, "cron", day_of_week="mon", hour=10, minute=0, args=[
            "Последнее напоминание по прошлой неделе. Если что-то было не так — особенно важно сообщить сейчас, чтобы мы оперативно исправили ситуацию."],
                          id="reminder3")
        scheduler.add_job(delete_nonresponders, "cron", day_of_week="mon", hour=10, minute=5, id="delete_users")
        
        # <<< ИЗМЕНЕНИЕ: Новая задача на отправку логов >>>
        scheduler.add_job(send_and_clear_logs, "cron", hour=21, minute=0, id="send_and_clear_logs")
        
    scheduler.start()
    logging.info("Планировщик задач запущен")


# ---------------- ЗАПУСК ----------------
async def main():
    # <<< ИЗМЕНЕНИЕ: Настройка логирования вызывается в самом начале >>>
    setup_logging()
    
    init_db()
    await setup_scheduler()
    logging.info("Бот запущен и готов к работе")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())