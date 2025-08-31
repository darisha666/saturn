import asyncio
import io
import os
import re
import time
from dataclasses import dataclass
from typing import Dict, Optional, Tuple

from aiogram import Bot, Dispatcher, F 
from aiogram.types import Message, FSInputFile
from aiogram.filters import Command
from aiogram.types import BufferedInputFile
from aiogram.enums import ParseMode
from aiogram.client.default import DefaultBotProperties


from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import PatternFill

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException

import os
from dotenv import load_dotenv


# Загружаем данные из .env
load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN")
SATURN_LOGIN = os.getenv("SATURN_LOGIN")
SATURN_PASSWORD = os.getenv("SATURN_PASSWORD")

# =========================
# ======= CONFIG ==========
# =========================

ASBROK_BASE = "https://asbrok.kz"
ASBROK_RMO  = "https://asbrok.kz/mqtt/rmo"

# Таймауты Selenium
SELENIUM_PAGE_TIMEOUT = 20
SELENIUM_ACTION_TIMEOUT = 15

# Цвета
FILL_GREEN = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # success
FILL_RED   = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")  # alarm/no response

# Разбор статусов по текстам уведомлений/страницы
NEGATIVE_TOKENS = [
    "не ответило", "не ответил", "не удалось", "ошибка", "тревога", "alarm"
]
POSITIVE_TOKENS = [
    "взято", "под охраной", "успешно", "успешно выполнено", "готово"
]

LITER_HEADER_CANDIDATES = ["литер", "литера", "liter", "code", "код"]  # по ним ищем нужную колонку


# =========================
# ====== AUTH STORE =======
# =========================

@dataclass
class UserAuth:
    device_id: str
    refresh_token: str


# =========================
# ==== SELENIUM CLIENT ====
# =========================

class SeleniumClient:
    def __init__(self, headless: bool = True):
        self.headless = headless
        self.driver: Optional[webdriver.Chrome] = None
        self.wait: Optional[WebDriverWait] = None

    def start(self):
        options = webdriver.ChromeOptions()
        if self.headless:
            options.add_argument("--headless=new")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--disable-gpu")
        options.add_argument("--window-size=1280,800")
        options.add_argument("--lang=ru-RU")
        service = Service(ChromeDriverManager().install())
        self.driver = webdriver.Chrome(service=service, options=options)
        self.driver.set_page_load_timeout(SELENIUM_PAGE_TIMEOUT)
        self.wait = WebDriverWait(self.driver, SELENIUM_ACTION_TIMEOUT)

    def stop(self):
        if self.driver:
            try:
                self.driver.quit()
            except Exception:
                pass
        self.driver = None
        self.wait = None

    def ensure_started(self):
        if not self.driver:
            self.start()

    def auth_with_tokens(self, device_id: str, refresh_token: str):
        """Поднимаем сессию: ставим куки и идём на RMO."""
        self.ensure_started()

        # 1) Зайдём на домен, чтобы можно было ставить cookies
        self.driver.get(ASBROK_BASE)
        time.sleep(1.5)

        # 2) Ставим куки
        set_cookie = self.driver.add_cookie
        domain = ".asbrok.kz"
        path = "/"

        def safe_add(name, value):
            try:
                set_cookie({"name": name, "value": value, "domain": domain, "path": path})
            except WebDriverException:
                pass

        safe_add("deviceId", device_id)
        safe_add("refreshToken", refresh_token)
        safe_add("Authorization", f"Bearer {refresh_token}")

        # 3) Переходим на страницу RMO
        self.driver.get(ASBROK_RMO)
        # Ждём появления поля поиска — индикатор, что мы в интерфейсе
        try:
            self.wait.until(
                EC.presence_of_element_located((By.CSS_SELECTOR, 'input[placeholder="Поиск по литеру"]'))
            )
        except TimeoutException:
            # интерфейс мог грузиться дольше, но продолжаем
            pass

    def run_test_and_take(self, liter: str) -> Tuple[str, str]:
        """
        Запускаем тест по литеру.
        Если устройство отвечает — пробуем нажать 'Взять'.
        Возвращаем (status, note), где status in {"green","red"}
        """
        self.ensure_started()

        # 1) Перейти на RMO, найти поле поиска и ввести литер
        self.driver.get(ASBROK_RMO)
        try:
            search = self.wait.until(
                EC.presence_of_element_located((By.CSS_SELECTOR, 'input[placeholder="Поиск по литеру"]'))
            )
        except TimeoutException:
            return "red", "Не найдено поле поиска литера"

        search.clear()
        search.send_keys(liter)
        # нажмём Enter
        try:
            search.submit()
        except Exception:
            pass
        time.sleep(1.5)

        # 2) Нажать кнопку "Тест" (несколько XPATH стратегий)
        test_btn_xpaths = [
            "//button[contains(@class,'ant-btn') and contains(., 'Тест')]",
            "//button[contains(@class,'ant-btn')]//*[contains(@class,'anticon-bug')]/ancestor::button",
        ]
        clicked = False
        for xp in test_btn_xpaths:
            try:
                btn = self.wait.until(EC.element_to_be_clickable((By.XPATH, xp)))
                btn.click()
                clicked = True
                break
            except TimeoutException:
                continue

        if not clicked:
            return "red", "Кнопка 'Тест' не найдена"

        # 3) Ждём уведомление о результате
        note_text = ""
        notif_selectors = [
            (By.CSS_SELECTOR, ".ant-notification-notice"),
            (By.CSS_SELECTOR, ".ant-message-notice-content"),
        ]

        def read_any_notification() -> Optional[str]:
            # ищем хоть один вид уведомления
            end_time = time.time() + SELENIUM_ACTION_TIMEOUT
            while time.time() < end_time:
                for by_, sel in notif_selectors:
                    try:
                        el = self.driver.find_element(by_, sel)
                        t = el.text.strip()
                        if t:
                            return t
                    except NoSuchElementException:
                        continue
                time.sleep(0.4)
            return None

        note_text = read_any_notification()
        # Если ничего — считаем, что нет ответа
        if not note_text:
            return "red", "Нет уведомления (возможно, устройство не ответило)"

        low = note_text.lower()

        # Простейшая эвристика: если явная ошибка/нет ответа/тревога — красный
        if any(tok in low for tok in NEGATIVE_TOKENS):
            return "red", note_text

        # 4) Если не было ошибок — пробуем "Взять"
        take_btn_xp = "//button[contains(@class,'ant-btn')]//span[normalize-space()='Взять']/.."
        try:
            take_btn = self.wait.until(EC.element_to_be_clickable((By.XPATH, take_btn_xp)))
            take_btn.click()
            # ждём итоговое уведомление
            after_take = read_any_notification() or ""
            if any(tok in (after_take or "").lower() for tok in NEGATIVE_TOKENS):
                # не взялось, но тест же ответил — считаем красным, потому что тревога остаётся
                return "red", after_take or "Не удалось взять"
            # либо успех, либо тихо — считаем зелёным
            if any(tok in (after_take or "").lower() for tok in POSITIVE_TOKENS):
                return "green", after_take
            return "green", after_take or "Ответило на тест и попытался взять"
        except TimeoutException:
            # кнопки "Взять" нет — бывает, если уже под охраной/не требуется
            # если тест ответил без негативных слов — считаем зелёным
            return "green", note_text


# =========================
# ==== EXCEL HANDLING =====
# =========================

def find_liter_column(ws: Worksheet) -> Optional[int]:
    """
    Пытаемся найти колонку по заголовку ('Литер' и т.п.).
    Возвращаем индекс колонки (1-based) или None.
    """
    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
        header_row = [str(c).strip().lower() if c is not None else "" for c in row]
        break
    if not header_row:
        return None

    for idx, name in enumerate(header_row, start=1):
        for cand in LITER_HEADER_CANDIDATES:
            if cand in name:
                return idx
    return None


LITER_REGEX = re.compile(r"\b\d{6}\b")


def extract_liter_from_row(row_values) -> Optional[str]:
    """
    Если не нашли колонку по заголовку — ищем 6-значный код в любой ячейке строки.
    """
    for v in row_values:
        if not v:
            continue
        s = str(v)
        m = LITER_REGEX.search(s)
        if m:
            return m.group(0)
    return None


def colorize_row(ws: Worksheet, row_idx: int, fill: PatternFill):
    """Красим всю строку в указанный цвет."""
    for cell in ws[row_idx]:
        cell.fill = fill


async def process_excel_file(
    file_bytes: bytes,
    selenium_client: SeleniumClient,
    auth: UserAuth
) -> bytes:
    """
    Основная логика:
    - читаем Excel из bytes
    - авторизуем Selenium под пользователя
    - по каждой строке ищем литер и запускаем тест/взять
    - красим строку
    - возвращаем готовый Excel как bytes
    """
    # Грузим книгу из памяти
    wb = load_workbook(io.BytesIO(file_bytes))
    ws = wb.active

    # Авторизация браузера
    await asyncio.to_thread(selenium_client.auth_with_tokens, auth.device_id, auth.refresh_token)

    # Определяем колонку с литером, если есть заголовок
    liter_col = find_liter_column(ws)

    # Идём по строкам, начиная со 2-й, если есть хедер
    start_row = 2 if liter_col else 1
    max_row = ws.max_row

    for r in range(start_row, max_row + 1):
        row_values = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        liter = None
        if liter_col:
            v = ws.cell(r, liter_col).value
            if v:
                m = LITER_REGEX.search(str(v))
                if m:
                    liter = m.group(0)
        else:
            liter = extract_liter_from_row(row_values)

        if not liter:
            # нет литера — пропускаем
            continue

        # Запускаем тест и попытку "Взять"
        status, note = await asyncio.to_thread(selenium_client.run_test_and_take, liter)

        # Красим строку
        if status == "green":
            colorize_row(ws, r, FILL_GREEN)
        else:
            colorize_row(ws, r, FILL_RED)

        # Можно вписывать комментарий/примечание в последнюю колонку (по желанию)
        # ws.cell(r, ws.max_column, value=note)

    # Сохраняем в память
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.read()


# =========================
# ====== TELEGRAM BOT =====
# =========================

bot = Bot(
    token=BOT_TOKEN,
    default=DefaultBotProperties(parse_mode=ParseMode.HTML)
)
dp = Dispatcher()

# Храним авторизацию по user_id
USER_AUTH: Dict[int, UserAuth] = {}

# Один Selenium на процесс (можно сделать пул)
selenium_client = SeleniumClient(headless=True)


@dp.message(Command("start", "help"))
async def cmd_start(message: Message):
    await message.answer(
        "Привет! Я бот для тестирования литеров и окраски Excel.\n\n"
        "<b>Команды</b>:\n"
        "• <code>/auth &lt;deviceId&gt; &lt;refreshToken&gt;</code> — авторизация\n"
        "• Просто пришли мне Excel-файл (.xlsx) — я проверю литеры, запущу тесты,\n"
        "  попробую «Взять» и верну готовый, покрашенный файл.\n\n"
        "Правила окраски:\n"
        "• <b>Зелёный</b> — литер ответил на тест и/или удалось взять.\n"
        "• <b>Красный</b> — тревога или нет ответа на тест.\n"
    )


@dp.message(Command("auth"))
async def cmd_auth(message: Message):
    parts = message.text.strip().split()
    if len(parts) < 3:
        await message.reply("Использование: <code>/auth &lt;deviceId&gt; &lt;refreshToken&gt;</code>")
        return
    device_id, refresh_token = parts[1], " ".join(parts[2:])
    USER_AUTH[message.from_user.id] = UserAuth(device_id=device_id, refresh_token=refresh_token)
    await message.reply("✅ Токены сохранены. Можешь отправлять Excel.")


@dp.message(F.document)
async def on_document(message: Message):
    if message.document is None:
        return

    filename = (message.document.file_name or "").lower()
    if not filename.endswith(".xlsx"):
        await message.reply("Пришли, пожалуйста, Excel-файл в формате .xlsx")
        return

    # проверка авторизации
    auth = USER_AUTH.get(message.from_user.id)
    if not auth:
        await message.reply("Сначала выполни авторизацию: <code>/auth &lt;deviceId&gt; &lt;refreshToken&gt;</code>")
        return

    # скачиваем файл
    file = await bot.get_file(message.document.file_id)
    file_bytes = await bot.download_file(file.file_path)
    file_data = file_bytes.read()

    await message.reply("Принял файл. Начинаю обработку… Это может занять немного времени ⏳")

    try:
        # Обработка Excel + Selenium
        processed_bytes = await process_excel_file(file_data, selenium_client, auth)

        # Отправляем готовый файл
        out_name = filename.replace(".xlsx", "_colored.xlsx")
        await message.answer_document(
            BufferedInputFile(processed_bytes, filename=out_name),
            caption="Готово ✅"
        )
    except Exception as e:
        await message.reply(f"❌ Ошибка обработки: <code>{e}</code>")


async def main():
    # Стартуем Selenium один раз
    selenium_client.start()
    try:
        await dp.start_polling(bot)
    finally:
        selenium_client.stop()


if __name__ == "__main__":
    asyncio.run(main())
