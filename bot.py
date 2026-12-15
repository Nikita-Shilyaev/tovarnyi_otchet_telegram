"""Telegram-бот товарного отчета (long polling).

Команды:
    /start     - приветствие, user_id (переслать разработчику для получения доступа) и список команд
    /updated   - дата обновления отчета из pipeline_state.csv (строка tovarnyi_otchet_tgbot)
    /report    - берет дату из pipeline_state.csv, находит на Drive папку с этой датой (ДД.ММ.ГГГГ)
                 и отправляет из нее один файл со всеми доступными филиалами
                 ({филиал1}_{филиал2}_..._{as_of}.xlsx - готовит app.py по таблице Users),
                 а при доступе all - общий отчет report.xlsx по всем филиалам
    /my_store - список доступных филиалов

Доступ берется из Google Таблицы Users (колонки user_id, access): user_id - числовой id в Telegram,
access - название филиала (значение в поле "магазин" отчета) или all.

Запуск:
    python bot.py            # слушать команды
    python bot.py --updated  # вывести дату обновления и выйти (без Telegram)
"""
import argparse
import logging
import os
import time
from pathlib import Path

import requests
from dotenv import load_dotenv

from app import (ACCESS_ALL, DATE_FORMAT, REPORT_FILENAME, REPORTS_FOLDER_ID, combo_filename, combo_name,
                 get_state_date, read_access)
from drive_client import download_bytes, find_child, get_drive_service, list_children

BASE_DIR = Path(__file__).parent

load_dotenv(BASE_DIR / ".env")

CREDS_PATH = BASE_DIR / os.environ["DRIVE_CREDS_PATH"]
TOKEN_PATH = BASE_DIR / os.environ["DRIVE_TOKEN_PATH"]
BOT_TOKEN = os.environ["TELEGRAM_BOT_TOKEN"]
XLSX_MIMETYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

API_URL = f"https://api.telegram.org/bot{BOT_TOKEN}"
POLL_TIMEOUT = 50  # сек, long polling

DEVELOPER_USERNAME = "@nshilyaev"  # кому пересылать user_id для получения доступа
COMMANDS_TEXT = ("Команды:\n"
                 "/report - получить отчет\n"
                 "/my_store - список доступных филиалов\n"
                 "/updated - дата обновления данных")
ERROR_TEXT = "Не удалось выполнить команду из-за технического сбоя. Попробуйте еще раз через несколько минут."

logger = logging.getLogger("bot")


def get_updated_date(service=None) -> str | None:
    """Дата обновления отчета из pipeline_state.csv (ДД.ММ.ГГГГ); None, если отчет еще не формировался."""
    state_date = get_state_date(service or get_drive_service(CREDS_PATH, TOKEN_PATH))
    return f"{state_date:{DATE_FORMAT}}" if state_date is not None else None


def send_message(chat_id: int, text: str) -> None:
    response = requests.post(f"{API_URL}/sendMessage", json={"chat_id": chat_id, "text": text}, timeout=30)
    response.raise_for_status()


def send_document(chat_id: int, filename: str, data: bytes) -> None:
    response = requests.post(
        f"{API_URL}/sendDocument",
        data={"chat_id": chat_id},
        files={"document": (filename, data, XLSX_MIMETYPE)},
        timeout=120,
    )
    response.raise_for_status()


def get_access(user_id: int) -> list[str]:
    """Филиалы пользователя из таблицы Users (по алфавиту); ['all'] - все филиалы; [] - нет доступа."""
    return read_access(get_drive_service(CREDS_PATH, TOKEN_PATH)).get(str(user_id), [])


def handle_start(chat_id: int, user_id: int) -> None:
    if get_access(user_id):
        access_text = "Доступ к отчету у вас уже есть."
    else:
        access_text = ("Доступа к отчету пока нет. Чтобы его получить, перешлите это сообщение разработчику "
                       f"{DEVELOPER_USERNAME} и укажите свой филиал.")
    send_message(chat_id, f"Здравствуйте! Это бот товарного отчета.\n\nВаш user_id: {user_id}\n{access_text}\n\n{COMMANDS_TEXT}")


def handle_updated(chat_id: int, user_id: int) -> None:
    as_of = get_updated_date()
    send_message(chat_id, f"Данные обновлены по {as_of}" if as_of else "Отчет еще не формировался")


def handle_my_store(chat_id: int, user_id: int) -> None:
    filials = get_access(user_id)
    if not filials:
        send_message(chat_id, f"Нет доступа. Ваш user_id: {user_id}")
    elif filials == [ACCESS_ALL]:
        send_message(chat_id, "Доступен отчет по всем филиалам")
    else:
        send_message(chat_id, ", ".join(filials))


def handle_report(chat_id: int, user_id: int) -> None:
    filials = get_access(user_id)
    if not filials:
        send_message(chat_id, f"Нет доступа. Ваш user_id: {user_id}")
        return

    service = get_drive_service(CREDS_PATH, TOKEN_PATH)
    as_of = get_updated_date(service)
    folder_id = find_child(service, REPORTS_FOLDER_ID, as_of, folder=True) if as_of else None
    if folder_id is None:
        send_message(chat_id, f"Отчет за {as_of} не найден" if as_of else "Отчет еще не формировался")
        return
    files = {child["name"]: child["id"] for child in list_children(service, folder_id)}

    if filials == [ACCESS_ALL]:
        if REPORT_FILENAME not in files:
            send_message(chat_id, f"Отчет за {as_of} не найден")
            return
        send_document(chat_id, f"Все филиалы_{as_of}.xlsx", download_bytes(service, files[REPORT_FILENAME]).getvalue())
        return

    # один файл на комбинацию филиалов пользователя (готовит app.py по таблице Users)
    file_id = files.get(combo_filename(filials))
    if file_id is None:
        # нет строк в отчете по этим филиалам или доступ добавлен после последнего обновления отчета
        send_message(chat_id, f"Отчет за {as_of} по филиалам {', '.join(filials)} не найден: нет данных "
                              "или доступ добавлен после обновления - файл появится при следующем обновлении")
        return
    send_document(chat_id, f"{combo_name(filials)}_{as_of}.xlsx", download_bytes(service, file_id).getvalue())


HANDLERS = {"/start": handle_start, "/updated": handle_updated, "/report": handle_report, "/my_store": handle_my_store}


def handle_update(update: dict) -> None:
    message = update.get("message") or {}
    text = message.get("text", "")
    if not text.startswith("/"):
        return
    command = text.split()[0].split("@")[0].lower()  # "/updated@bot_name" -> "/updated"
    handler = HANDLERS.get(command)
    if handler:
        chat_id = message["chat"]["id"]
        try:
            handler(chat_id, message["from"]["id"])
        except Exception:
            logger.exception("Ошибка команды %s", command)
            send_message(chat_id, ERROR_TEXT)  # если и это не отправится, ошибку запишет run()


def run() -> None:
    offset = None
    logger.info("Бот запущен")
    while True:
        try:
            response = requests.get(
                f"{API_URL}/getUpdates",
                params={"timeout": POLL_TIMEOUT, "offset": offset},
                timeout=POLL_TIMEOUT + 10,
            )
            response.raise_for_status()
            for update in response.json()["result"]:
                offset = update["update_id"] + 1
                try:
                    handle_update(update)
                except Exception:
                    logger.exception("Ошибка обработки update %s", update["update_id"])
        except requests.RequestException:
            logger.exception("Ошибка getUpdates, повтор через 5 сек")
            time.sleep(5)


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    logging.getLogger("httpx").setLevel(logging.WARNING)
    parser = argparse.ArgumentParser()
    parser.add_argument("--updated", action="store_true", help="вывести дату обновления и выйти")
    args = parser.parse_args()
    if args.updated:
        print(get_updated_date() or "Отчет еще не формировался")
    else:
        run()
