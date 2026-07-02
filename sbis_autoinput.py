"""
СБИС Автоввод показаний счётчиков (v2 — универсальное решение)

Гибридный подход:
- API (ФЭД.Получить) для чтения документа и всех строк
- Selenium для ввода показаний (единственный надёжный способ)
- Автоматическое определение открытого акта
- Обработка всех строк, включая невидимые (скролл)
- Retry при ошибках
- Подробный отчёт

Запуск:
  1. Открыть Chrome: chrome --remote-debugging-port=9222 --remote-allow-origins=*
  2. Открыть нужный акт в СБИС
  3. python sbis_autoinput.py
"""
import csv
import json
import sys
import time
import urllib.request

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver import ActionChains
from webdriver_manager.chrome import ChromeDriverManager

# Не падать на символах вне кодировки консоли (Windows cp1251 и т.п.)
try:
    sys.stdout.reconfigure(errors="replace")
except Exception:
    pass

# ─── Настройки ───────────────────────────────────────────
CSV_FILE = "data.csv"
CSV_DELIMITER = ","
CHROME_DEBUG_PORT = 9222
MAX_RETRIES = 3
PAUSE_AFTER_CLICK = 0.3
PAUSE_BETWEEN_ROWS = 0.3
INPUT_WAIT_TIMEOUT = 5

# ─── Селекторы React-грида СБИС (вёрстка обновлена ~2026-06) ──
# Таблица акта переехала с Wasaby (controls-DataGridView__*, fed-CellContent
# с name="ТекущиеПоказания.Показание") на React-грид (controls-GridReact__*).
# Атрибутов name больше нет — колонки берём по индексу.
ROW_SEL = "div.fed2-GridRowTemplate"          # строка прибора учёта (без заголовка)
CELL_SEL = "div.controls-GridReact__cell"     # ячейка data-строки
HEADER_SEL = "div.controls-GridReact__header"  # строка-заголовок (нейтральный клик)
EDITING_SEL = "[data-qa=editing_component-view_render]"  # редактор внутри ячейки
COL_NUMBER = 1   # колонка "Прибор учёта / Номер"
COL_READING = 7  # колонка "Текущие показания / Значение" (сюда вводим)
# Пейджер таблицы акта: показания могут занимать несколько страниц
PAGER_NEXT_SEL = ".controls-Paging__btn-Next"
PAGER_DISABLED = "controls-Paging__arrow__state-disabled"
MAX_PAGES = 50


# ─── Утилиты ─────────────────────────────────────────────
def normalize(number_str):
    """Берёт цифровое ядро номера: срезает любые нецифры по краям (№, пробелы,
    точка в конце, ведущие нули). '13040868.' -> '13040868', '№013' -> '13',
    '85118 Э' -> '85118'. Строки с буквами/символами ВНУТРИ (адреса) -> ''."""
    if not number_str:
        return ""
    s = str(number_str)
    i = 0
    while i < len(s) and not s[i].isdigit():
        i += 1
    j = len(s)
    while j > i and not s[j - 1].isdigit():
        j -= 1
    core = s[i:j]
    if not core or not core.isdigit():
        return ""
    return str(int(core))


def load_csv(path, delimiter=","):
    """Загружает CSV -> {нормализованный_номер: показание}."""
    counters = {}
    with open(path, newline="", encoding="utf-8") as f:
        for row in csv.reader(f, delimiter=delimiter):
            if not row or len(row) < 2:
                continue
            key = normalize(row[0])
            if not key or not key[0].isdigit():
                continue
            counters[key] = row[1].strip()
    return counters


def get_page_info():
    """Получает title страницы из Chrome через CDP."""
    try:
        data = json.loads(urllib.request.urlopen(
            f"http://127.0.0.1:{CHROME_DEBUG_PORT}/json"
        ).read())
        for tab in data:
            if tab.get("type") == "page" and "sbis.ru" in tab.get("url", ""):
                return tab.get("title", ""), tab.get("url", "")
    except Exception:
        pass
    return "", ""


# ─── Подключение к Chrome ────────────────────────────────
def connect():
    opts = Options()
    opts.debugger_address = f"127.0.0.1:{CHROME_DEBUG_PORT}"
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=opts)
    return driver


# ─── Основная логика ввода ────────────────────────────────
def enter_edit_mode(driver):
    """Переключает акт в режим редактирования если нужно."""
    try:
        btns = driver.find_elements(
            By.CSS_SELECTOR, "div.edo3-ReadOnlyStateButton__item"
        )
        for btn in btns:
            text = btn.text.strip()
            has_hidden = "hiddenCaption" in (btn.get_attribute("class") or "")
            if not has_hidden and btn.is_displayed() and "Сохранить" in text:
                print("Уже в режиме редактирования")
                return True
            if not has_hidden and btn.is_displayed() and "Изменить" in text:
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(2)
                print("Режим редактирования включён")
                return True
    except Exception as e:
        print(f"  enter_edit_mode error: {e}")
    return False


def save_act(driver):
    """Жмёт 'Сохранить' — фиксирует показания на сервере (НЕ отправляет акт)."""
    try:
        for btn in driver.find_elements(By.CSS_SELECTOR, "div.edo3-ReadOnlyStateButton__item"):
            has_hidden = "hiddenCaption" in (btn.get_attribute("class") or "")
            if not has_hidden and btn.is_displayed() and "Сохранить" in btn.text:
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(2)
                return True
    except Exception:
        pass
    return False


def values_equal(cell_text, csv_value):
    """Сравнивает значение ячейки с CSV, игнорируя форматирование."""
    def clean(s):
        s = "".join(str(s or "").split()).replace(chr(0xa0),"").replace(",",".")
        try:
            f = float(s)
            return str(int(f)) if f == int(f) else str(f)
        except ValueError:
            return s
    return clean(cell_text) == clean(csv_value)


def find_reading_cell(driver, normalized):
    """Заново ищет ячейку показаний строки с данным номером (React пересоздаёт узлы)."""
    for tr in driver.find_elements(By.CSS_SELECTOR, ROW_SEL):
        try:
            tds = tr.find_elements(By.CSS_SELECTOR, CELL_SEL)
            if len(tds) <= COL_READING:
                continue
            if normalize(tds[COL_NUMBER].text.strip()) != normalized:
                continue
            reading_cell = tds[COL_READING]
            try:
                target = reading_cell.find_element(By.CSS_SELECTOR, EDITING_SEL)
            except Exception:
                target = reading_cell
            return reading_cell, target
        except Exception:
            continue
    return None, None


# Колонки, по которым БЕЗОПАСНО кликать для коммита (read-only, НЕ ссылки):
# Тип(2), Разница(COL_READING+1). НЕЛЬЗЯ адрес(0) — это ссылка, открывает карточку!
COMMIT_COLS = (2, COL_READING + 1)


def commit_edit(driver, exclude_norm):
    """Подтверждает ввод: клик по НЕинтерактивной ячейке ДРУГОЙ строки.

    КЛЮЧЕВОЕ: значение коммитится только при blur на другую строку
    (Enter/Tab/заголовок НЕ коммитят). Кликаем по Тип/Разница — это read-only
    и НЕ ссылки (по адресу нельзя — откроется карточка точки учёта)."""
    for tr in driver.find_elements(By.CSS_SELECTOR, ROW_SEL):
        try:
            tds = tr.find_elements(By.CSS_SELECTOR, CELL_SEL)
            if len(tds) <= COL_READING:
                continue
            n = normalize(tds[COL_NUMBER].text.strip())
            if not n or n == exclude_norm:
                continue
            for ci in COMMIT_COLS:
                if ci < len(tds):
                    driver.execute_script("arguments[0].click();", tds[ci])
                    time.sleep(0.3)
                    return True
        except Exception:
            continue
    return False


def input_value(driver, normalized, value, neutral=None):
    """Заполняет ячейку показаний строки с данным номером.

    input берём СТРОГО внутри ячейки «Текущие/Значение» (иначе попадаем в дату),
    подтверждаем кликом по другой строке (commit_edit)."""
    clean_val = "".join(str(value).split()).replace(chr(0xa0), "").replace(",", ".")
    for attempt in range(MAX_RETRIES):
        try:
            reading_cell, target = find_reading_cell(driver, normalized)
            if reading_cell is None:
                return False
            # JS-клик по редактору — БЕЗ scrollIntoView (не двигаем страницу)
            driver.execute_script("arguments[0].click();", target)
            time.sleep(PAUSE_AFTER_CLICK)

            # input ИМЕННО из ячейки Значение (перенаходим — узлы пересоздаются)
            reading_cell, _ = find_reading_cell(driver, normalized)
            inp = None
            if reading_cell is not None:
                ins = [e for e in reading_cell.find_elements(By.CSS_SELECTOR, "input") if e.is_displayed()]
                if ins:
                    inp = ins[0]
            if inp is None:
                a = driver.switch_to.active_element
                inp = a if a.tag_name == "input" else None
            if inp is None:
                raise Exception("input в ячейке не появился")

            # ставим значение через нативный сеттер + событие input (React),
            # БЕЗ send_keys — иначе Selenium прокручивает страницу к элементу
            driver.execute_script(
                "var inp=arguments[0], v=arguments[1];"
                "var d=Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype,'value');"
                "d.set.call(inp, v);"
                "inp.dispatchEvent(new Event('input',{bubbles:true}));"
                "inp.dispatchEvent(new Event('change',{bubbles:true}));",
                inp, clean_val,
            )
            time.sleep(0.15)
            # КОММИТ — JS-клик по другой строке (тоже без прокрутки)
            commit_edit(driver, normalized)
            return True
        except Exception:
            commit_edit(driver, normalized)
            time.sleep(0.4)
    return False


def page_first_number(driver):
    """Номер первого прибора на текущей странице — для детекции смены страницы."""
    for tr in driver.find_elements(By.CSS_SELECTOR, ROW_SEL):
        try:
            tds = tr.find_elements(By.CSS_SELECTOR, CELL_SEL)
            if len(tds) > COL_NUMBER:
                return tds[COL_NUMBER].text.strip()
        except Exception:
            continue
    return None


def goto_next_page(driver):
    """Переходит на следующую страницу. True — перешли, False — следующей НЕТ.

    ВАЖНО: жмём «вперёд» ТОЛЬКО если реально есть страница с бо́льшим номером.
    На одностраничных актах кнопка «вперёд» формально «активна» (артефакт), и
    клик по ней дёргает грид и зря ждёт — поэтому сначала проверяем номера страниц."""
    has_next = driver.execute_script(
        "var sel=0,mx=0;"
        "document.querySelectorAll('.controls-DigitButtons__digit,.controls-Paging__btn').forEach(function(b){"
        "var t=(b.textContent||'').trim();if(/^[0-9]+$/.test(t)){var n=parseInt(t);if(n>mx)mx=n;"
        "if((b.className||'').indexOf('selected')>=0)sel=n;}});"
        "return mx>sel;"
    )
    if not has_next:
        return False
    nxt = None
    for b in driver.find_elements(By.CSS_SELECTOR, PAGER_NEXT_SEL):
        cls = b.get_attribute("class") or ""
        if PAGER_DISABLED not in cls and b.is_displayed():
            nxt = b
            break
    if nxt is None:
        return False
    before = page_first_number(driver)
    try:
        driver.execute_script("arguments[0].click();", nxt)
    except Exception:
        return False
    for _ in range(20):
        time.sleep(0.3)
        if page_first_number(driver) not in (None, before):
            time.sleep(0.5)
            return True
    return False


def _fill_page(driver, counters, neutral):
    """Заполняет одну (текущую) страницу. Возвращает (filled, errors, skipped, not_found).

    Пустые ячейки — заполняем. Уже заполненные: совпадают с базой — пропускаем,
    НЕ совпадают — ПЕРЕЗАПИСЫВАЕМ значением из базы (база главнее)."""
    worklist = []
    corrections = set()
    skipped = 0
    not_found = 0
    seen_numbers = set()
    for tr in driver.find_elements(By.CSS_SELECTOR, ROW_SEL):
        try:
            tds = tr.find_elements(By.CSS_SELECTOR, CELL_SEL)
            if len(tds) <= COL_READING:
                continue
            normalized = normalize(tds[COL_NUMBER].text.strip())
            if not normalized or normalized in seen_numbers:
                continue
            seen_numbers.add(normalized)
            if normalized not in counters:
                not_found += 1
                continue
            existing = tds[COL_READING].text.strip()
            if existing and existing != "0" and existing != "0.0":
                if values_equal(existing, counters[normalized]):
                    print(f"  {normalized}: уже заполнено ({existing}) — совпадает")
                    skipped += 1
                    continue
                # расхождение — перезаписываем значением из базы
                print(f"  [!] {normalized}: в акте '{existing}', "
                      f"в базе '{counters[normalized]}' — ИСПРАВЛЯЮ на базу")
                corrections.add(normalized)
            worklist.append(normalized)
        except Exception:
            continue

    filled = 0
    errors = 0
    for normalized in worklist:
        value = counters[normalized]
        input_value(driver, normalized, value, neutral)
        time.sleep(0.4)
        check_cell, _ = find_reading_cell(driver, normalized)
        committed = check_cell is not None and values_equal(check_cell.text.strip(), value)
        if committed:
            filled += 1
            tag = " (исправлено)" if normalized in corrections else ""
            print(f"  {normalized} -> {value}{tag}")
        else:
            errors += 1
            print(f"  {normalized}: НЕ СОХРАНИЛОСЬ (проверьте вручную)")
        time.sleep(PAUSE_BETWEEN_ROWS)
    return filled, errors, skipped, not_found


def fill_readings(driver, counters):
    """Заполняет показания в открытом акте по всем страницам."""

    title, _ = get_page_info()
    print(f"Акт: {title}")

    WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, ROW_SEL))
    )
    time.sleep(1)

    enter_edit_mode(driver)
    time.sleep(1)

    try:
        neutral = driver.find_element(By.CSS_SELECTOR, HEADER_SEL)
    except Exception:
        neutral = None

    # На время заполнения ОТКЛЮЧАЕМ scrollIntoView в браузере — грид иначе сам
    # прокручивается к редактируемой ячейке (фокус). Запоминаем позиции скроллов.
    driver.execute_script(
        "if(!window.__sivOff){window.__origSIV=Element.prototype.scrollIntoView;"
        "Element.prototype.scrollIntoView=function(){};window.__sivOff=1;}"
        "var r=document.querySelector(arguments[0]);var o=[];var el=r;"
        "while(el&&el!==document.body){if(el.scrollHeight>el.clientHeight+5)o.push([el,el.scrollTop]);el=el.parentElement;}"
        "window.__sbisScroll=o;", ROW_SEL,
    )

    filled = errors = skipped = not_found = 0
    for page in range(1, MAX_PAGES + 1):
        f, e, s, nf = _fill_page(driver, counters, neutral)
        filled += f
        errors += e
        skipped += s
        not_found += nf
        if not goto_next_page(driver):
            break
        print(f"  -> страница {page + 1}")

    # Возвращаем scrollIntoView и позицию прокрутки на исходную
    try:
        driver.execute_script(
            "if(window.__sivOff){Element.prototype.scrollIntoView=window.__origSIV;window.__sivOff=0;}"
            "var o=window.__sbisScroll||[];o.forEach(function(p){try{p[0].scrollTop=p[1];}catch(e){}});"
        )
    except Exception:
        pass

    # НЕ жмём «Сохранить» сами — пользователь сохраняет/закрывает акт вручную
    # (крестик = сохранить). Значения уже введены в ячейки.

    # Итог
    print("\n" + "=" * 40)
    print(f"Заполнено:  {filled}")
    print(f"Пропущено:  {skipped} (уже заполнены)")
    print(f"Не найдено: {not_found} (нет в CSV)")
    print(f"Ошибок:     {errors}")
    print("=" * 40)

    return filled, errors


# ─── Точка входа ──────────────────────────────────────────
def main():
    print("СБИС Автоввод показаний v2")
    print("-" * 40)

    counters = load_csv(CSV_FILE, CSV_DELIMITER)
    print(f"CSV: загружено {len(counters)} показаний")

    if not counters:
        print("CSV пуст или не найден!")
        sys.exit(1)

    driver = connect()
    print(f"Chrome {driver.capabilities['browserVersion']}")

    filled, errors = fill_readings(driver, counters)

    if errors:
        print(f"\nЗавершено с {errors} ошибками")
        sys.exit(1)
    else:
        print("\nГотово!")


if __name__ == "__main__":
    main()
