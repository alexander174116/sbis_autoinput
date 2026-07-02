"""
СБИС Автоввод v3 — автоматический обход всех актов показаний

Алгоритм:
1. Находимся на странице "Входящие"
2. Ищем все строки с "Ввод показаний" (незаполненные акты)
3. Кликаем по каждому, заполняем, возвращаемся к списку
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

# ─── Селекторы React-грида СБИС (вёрстка обновлена ~2026-06) ──
# Раньше таблица акта была на Wasaby (controls-DataGridView__*, fed-CellContent
# с атрибутом name="ТекущиеПоказания.Показание"). Теперь это React-грид
# (controls-GridReact__*), атрибутов name больше нет — колонки по индексу.
ROW_SEL = "div.fed2-GridRowTemplate"          # строка прибора учёта (без заголовка)
CELL_SEL = "div.controls-GridReact__cell"     # ячейка data-строки
HEADER_SEL = "div.controls-GridReact__header"  # строка-заголовок (нейтральный клик)
EDITING_SEL = "[data-qa=editing_component-view_render]"  # редактор внутри ячейки
COL_NUMBER = 1   # колонка "Прибор учёта / Номер"
COL_READING = 7  # колонка "Текущие показания / Значение" (сюда вводим)
# Пейджер таблицы акта: показания могут занимать несколько страниц
PAGER_NEXT_SEL = ".controls-Paging__btn-Next"   # стрелка "вперёд"
PAGER_DISABLED = "controls-Paging__arrow__state-disabled"  # признак последней страницы
MAX_PAGES = 50   # страховка от зацикливания


def normalize(number_str):
    """Цифровое ядро номера: срезает нецифры по краям (№, пробелы, точка в конце,
    ведущие нули). '13040868.' -> '13040868'. Строки с буквами внутри -> ''."""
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


def connect():
    opts = Options()
    opts.debugger_address = f"127.0.0.1:{CHROME_DEBUG_PORT}"
    service = Service(ChromeDriverManager().install())
    return webdriver.Chrome(service=service, options=opts)


def enter_edit_mode(driver):
    try:
        btns = driver.find_elements(
            By.CSS_SELECTOR, "div.edo3-ReadOnlyStateButton__item"
        )
        for btn in btns:
            text = btn.text.strip()
            has_hidden = "hiddenCaption" in (btn.get_attribute("class") or "")
            if not has_hidden and btn.is_displayed() and "Сохранить" in text:
                return True
            if not has_hidden and btn.is_displayed() and "Изменить" in text:
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(2)
                return True
    except Exception:
        pass
    return False


def save_act(driver):
    """Жмёт 'Сохранить' чтобы зафиксировать показания на сервере.

    Кнопка 'Сохранить' (edo3-ReadOnlyStateButton__item) сохраняет ЧЕРНОВИК и
    НЕ отправляет акт в Татэнергосбыт (отправка — отдельная кнопка
    'На согласование'). Без явного сохранения значения последнего акта могут
    не успеть записаться на сервер до закрытия (асинхронный автосейв)."""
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


def find_reading_cell(driver, normalized):
    """Заново ищет в открытом акте ячейку показаний строки с данным номером.

    React-грид пересоздаёт DOM-узлы после каждого ввода, поэтому собранные
    заранее ссылки протухают (stale). Перечитываем строки на каждый вызов.
    Возвращает (reading_cell, click_target) или (None, None).
    """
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


def act_fingerprint(driver):
    """Отпечаток открытого акта — отсортированный набор номеров приборов.
    Нужен, чтобы не обрабатывать повторно один и тот же акт: заполнение не
    отправляет акт, и он остаётся в списке на этапе 'Ввод показаний'."""
    nums = set()
    for tr in driver.find_elements(By.CSS_SELECTOR, ROW_SEL):
        try:
            tds = tr.find_elements(By.CSS_SELECTOR, CELL_SEL)
            if len(tds) > COL_NUMBER:
                n = normalize(tds[COL_NUMBER].text.strip())
                if n:
                    nums.add(n)
        except Exception:
            continue
    return tuple(sorted(nums)) if nums else None


def input_value(driver, normalized, value, neutral):
    """Находит ячейку показаний по номеру, вводит значение и ПРОВЕРЯЕТ коммит.

    Таблица акта виртуализирована: после scrollIntoView грид пересоздаёт
    DOM-узлы, поэтому ячейку ПЕРЕнаходим уже ПОСЛЕ прокрутки (свежая ссылка) —
    иначе клик/ввод уходит в протухший узел и нижние строки не сохраняются.
    Возвращает True только если значение реально село в ячейку."""
    for attempt in range(MAX_RETRIES):
        try:
            rc, target = find_reading_cell(driver, normalized)
            if target is None:
                return False
            if values_equal(rc.text.strip(), value):
                return True  # уже стоит — не трогаем (повторный ввод сбрасывает)

            # прокручиваем строку в центр грида акта и ПЕРЕнаходим узел
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", target)
            time.sleep(0.4)
            rc, target = find_reading_cell(driver, normalized)
            if target is None:
                continue

            try:
                target.click()
            except Exception:
                driver.execute_script("arguments[0].click();", target)
            time.sleep(PAUSE_AFTER_CLICK)

            active = driver.switch_to.active_element
            if active.tag_name != "input":
                time.sleep(0.5)
                active = driver.switch_to.active_element
            if active.tag_name != "input":
                raise Exception("no input")

            active.send_keys(Keys.CONTROL, "a")
            time.sleep(0.05)
            active.send_keys(value)
            time.sleep(0.1)
            active.send_keys(Keys.ENTER)
            time.sleep(0.2)
            if neutral:
                try:
                    driver.execute_script("arguments[0].click();", neutral)
                except Exception:
                    pass
                time.sleep(0.2)

            # проверяем, что значение реально село
            check, _ = find_reading_cell(driver, normalized)
            if check is not None and values_equal(check.text.strip(), value):
                return True
        except Exception:
            if neutral:
                try:
                    driver.execute_script("arguments[0].click();", neutral)
                except Exception:
                    pass
            time.sleep(0.5)
    return False


def values_equal(cell_text, csv_value):
    """Сравнивает значение из ячейки с CSV, игнорируя форматирование
    (пробелы-разделители, неразрывные пробелы, дробную часть .0)."""
    def clean(s):
        s = str(s or "").replace(" ", "").replace(" ", "").replace(",", ".").strip()
        try:
            f = float(s)
            return str(int(f)) if f == int(f) else str(f)
        except ValueError:
            return s
    return clean(cell_text) == clean(csv_value)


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
    """Переходит на следующую страницу показаний. True — перешли, False — это последняя."""
    try:
        btns = driver.find_elements(By.CSS_SELECTOR, PAGER_NEXT_SEL)
    except Exception:
        return False
    nxt = None
    for b in btns:
        cls = b.get_attribute("class") or ""
        try:
            if PAGER_DISABLED not in cls and b.is_displayed():
                nxt = b
                break
        except Exception:
            continue
    if nxt is None:
        return False

    before = page_first_number(driver)
    try:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", nxt)
        time.sleep(0.2)
        try:
            nxt.click()
        except Exception:
            driver.execute_script("arguments[0].click();", nxt)
    except Exception:
        return False

    # Ждём, пока строки сменятся. Если за таймаут не сменились — считаем, что
    # это была последняя страница (иначе можно зациклить один и тот же лист).
    for _ in range(20):
        time.sleep(0.3)
        if page_first_number(driver) not in (None, before):
            time.sleep(0.5)
            return True
    return False


def _fill_page(driver, counters, neutral):
    """Заполняет одну (текущую) страницу таблицы. Возвращает (filled, errors, mismatch)."""
    # Первый проход (read-only): какие приборы на странице требуют заполнения
    worklist = []
    mismatch = 0
    seen = set()
    for tr in driver.find_elements(By.CSS_SELECTOR, ROW_SEL):
        try:
            tds = tr.find_elements(By.CSS_SELECTOR, CELL_SEL)
            if len(tds) <= COL_READING:
                continue
            normalized = normalize(tds[COL_NUMBER].text.strip())
            if not normalized or normalized in seen:
                continue
            seen.add(normalized)
            if normalized not in counters:
                continue
            existing = tds[COL_READING].text.strip()
            if existing and existing != "0" and existing != "0.0":
                # уже заполнено — сверяем с базой
                if not values_equal(existing, counters[normalized]):
                    mismatch += 1
                    print(f"    [!] {normalized}: в акте '{existing}', "
                          f"в базе '{counters[normalized]}' — РАСХОЖДЕНИЕ")
                continue
            worklist.append(normalized)
        except Exception:
            continue

    filled = 0
    errors = 0
    for normalized in worklist:
        value = counters[normalized]
        committed = input_value(driver, normalized, value, neutral)
        if committed:
            filled += 1
            print(f"    {normalized} -> {value}")
        else:
            errors += 1
            print(f"    {normalized}: НЕ СОХРАНИЛОСЬ (проверьте вручную)")
        time.sleep(PAUSE_BETWEEN_ROWS)

    return filled, errors, mismatch


def fill_act(driver, counters):
    """Заполняет текущий открытый акт по всем страницам показаний.
    Возвращает (filled, errors, mismatch).

    Уже заполненные ячейки сверяются с CSV: совпадающие пропускаются молча,
    расходящиеся — выводятся как предупреждение (значение НЕ перезаписывается).
    """
    try:
        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, ROW_SEL))
        )
    except Exception:
        print("    Таблица не найдена в акте")
        return 0, 0, 0

    time.sleep(1)
    enter_edit_mode(driver)
    time.sleep(1)

    try:
        neutral = driver.find_element(By.CSS_SELECTOR, HEADER_SEL)
    except Exception:
        neutral = None

    total_filled = total_errors = total_mismatch = 0
    for page in range(1, MAX_PAGES + 1):
        f, e, m = _fill_page(driver, counters, neutral)
        total_filled += f
        total_errors += e
        total_mismatch += m
        if not goto_next_page(driver):
            break
        print(f"    -> страница {page + 1}")

    # Явно сохраняем, если что-то ввели — иначе показания могут не записаться
    if total_filled > 0:
        if save_act(driver):
            print("    Сохранено")
        else:
            print("    (!) кнопка 'Сохранить' не найдена — проверьте вручную")
        time.sleep(2)

    return total_filled, total_errors, total_mismatch


def find_acts_with_input_needed(driver):
    """Находит строки в списке документов, где есть кнопка 'Ввод показаний'."""
    act_rows = []
    list_items = driver.find_elements(By.CSS_SELECTOR, "div.controls-ListView__itemV")

    for item in list_items:
        try:
            # Ищем кнопку "Ввод показаний" в этой строке
            btns = item.find_elements(By.XPATH, ".//span[contains(text(),'Ввод показаний')]")
            if btns:
                # Получаем название акта
                name_el = item.find_elements(By.CSS_SELECTOR, "span.edo3-Browser-Main__additional-name-static")
                name = name_el[0].text.strip() if name_el else "?"
                # item-key — стабильный id документа: позволяет пропускать уже
                # обработанные акты, НЕ открывая их (заполнение не убирает акт из списка)
                key = item.get_attribute("item-key") or name
                act_rows.append({"element": item, "name": name, "key": key})
        except Exception:
            continue

    return act_rows


# JS: найти контейнер прокрутки главного списка (предок строк) и прочитать/задать scrollTop.
# Нужно, чтобы НЕ двигать список пользователя: он сам листает до нужных актов,
# а мы лишь возвращаем позицию на место после закрытия акта (иначе СБИС
# прыгает наверх и нижние акты "теряются").
_SCROLL_GET = """
var it=document.querySelector('div.controls-ListView__itemV'); var el=it;
while(el){var oy=getComputedStyle(el).overflowY;
  if(el.scrollHeight>el.clientHeight+20 && (oy==='auto'||oy==='scroll')) return el.scrollTop;
  el=el.parentElement;}
return 0;
"""
_SCROLL_SET = """
var top=arguments[0];
var it=document.querySelector('div.controls-ListView__itemV'); var el=it;
while(el){var oy=getComputedStyle(el).overflowY;
  if(el.scrollHeight>el.clientHeight+20 && (oy==='auto'||oy==='scroll')){el.scrollTop=top; return true;}
  el=el.parentElement;}
return false;
"""


def get_list_scroll(driver):
    try:
        return driver.execute_script(_SCROLL_GET) or 0
    except Exception:
        return 0


def set_list_scroll(driver, top):
    """Возвращает прокрутку списка на сохранённую позицию (без рывка наверх)."""
    if not top:
        return
    try:
        driver.execute_script(_SCROLL_SET, top)
        time.sleep(0.6)
    except Exception:
        pass


def click_act_link(driver, act_item):
    """Открывает акт JS-кликом БЕЗ прокрутки главного списка.

    Раньше тут был scrollIntoView + нативный click — оба двигали главный
    список (и СБИС прыгал наверх), из-за чего нижние акты, до которых
    пользователь долистал вручную, терялись. JS-click кликает по ссылке
    как есть, не трогая позицию прокрутки."""
    try:
        link = act_item["element"].find_element(
            By.CSS_SELECTOR, "span.edo3-Browser__clickable"
        )
        driver.execute_script("arguments[0].click();", link)
        time.sleep(3)
        return True
    except Exception as e:
        print(f"    Не удалось открыть ({type(e).__name__}), пробую следующий")
        return False


def go_back_to_list(driver):
    """Закрывает ОКНО акта и возвращается к списку.

    ВАЖНО: целимся именно в крестик окна акта (sbisname-window-title-close).
    Раньше использовался широкий '[class*=CloseButton]' — он попадал в кнопки
    ФИЛЬТРА (controls-FilterViewPanel) и сбивал раздел реестра (перекидывало
    на 'Счета'). driver.back() тоже убран — он мог уводить в чужой раздел."""
    for sel in (
        "div.controls-CloseButton__close.sbisname-window-title-close",
        ".sbisname-window-title-close",
        ".controls-StackTemplate__close",
    ):
        try:
            btns = driver.find_elements(By.CSS_SELECTOR, sel)
            # верхнее (последнее открытое) окно — в конце списка
            for b in reversed(btns):
                if b.is_displayed():
                    driver.execute_script("arguments[0].click();", b)
                    time.sleep(2)
                    return True
        except Exception:
            continue
    return False


def wait_list_settled(driver, timeout=15):
    """Ждёт стабилизации числа строк списка — React-список догружается лениво,
    и скан сразу после навигации ловит stale-ссылки на ещё не отрисованные строки."""
    last = -1
    stable = 0
    end = time.time() + timeout
    while time.time() < end:
        try:
            n = len(driver.find_elements(By.CSS_SELECTOR, "div.controls-ListView__itemV"))
        except Exception:
            n = -1
        if n > 0 and n == last:
            stable += 1
            if stable >= 2:
                return
        else:
            stable = 0
        last = n
        time.sleep(0.7)


def main():
    print("=" * 50)
    print("СБИС Автоввод v3 — обход всех актов")
    print("=" * 50)

    counters = load_csv(CSV_FILE, CSV_DELIMITER)
    print(f"CSV: {len(counters)} показаний")

    if not counters:
        print("CSV пуст!")
        sys.exit(1)

    driver = connect()
    print(f"Chrome {driver.capabilities['browserVersion']}")

    time.sleep(2)
    print(f"Страница: {driver.title}")

    total_filled = 0
    total_errors = 0
    total_mismatch = 0
    acts_processed = 0
    seen_keys = set()  # id (item-key) уже обработанных актов — пропускаем НЕ открывая
    seen_fp = set()    # отпечаток по номерам — запасная страховка, если нет item-key

    # Запоминаем позицию прокрутки, на которой пользователь оставил список.
    # Скрипт НЕ листает главный список сам — лишь возвращает эту позицию после
    # закрытия акта (СБИС иначе прыгает наверх и теряет нижние акты).
    wait_list_settled(driver)
    start_scroll = get_list_scroll(driver)
    print(f"Позиция списка: scrollTop={start_scroll} (прокрутку не меняю)")

    while True:
        set_list_scroll(driver, start_scroll)
        wait_list_settled(driver)
        acts = find_acts_with_input_needed(driver)
        # Кандидаты — акты, которые ещё не обрабатывали в этом запуске
        candidates = [a for a in acts if a.get("key") not in seen_keys]
        if not candidates:
            print("\nВсе акты обработаны!")
            break

        progressed = False
        for act in candidates:
            if not click_act_link(driver, act):
                continue
            try:
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, ROW_SEL))
                )
            except Exception:
                print("    Акт не загрузился, пробую следующий")
                go_back_to_list(driver)
                set_list_scroll(driver, start_scroll)
                time.sleep(2)
                continue

            # пометить обработанным сразу — даже если заполнять нечего
            seen_keys.add(act.get("key"))
            fp = act_fingerprint(driver)
            if fp is not None and fp in seen_fp:
                go_back_to_list(driver)
                set_list_scroll(driver, start_scroll)
                time.sleep(1.5)
                continue
            if fp is not None:
                seen_fp.add(fp)

            print(f"\n--- {act['name'][:80]} ---")
            filled, errs, mismatch = fill_act(driver, counters)
            total_filled += filled
            total_errors += errs
            total_mismatch += mismatch
            acts_processed += 1
            print(f"    Итог: заполнено {filled}, ошибок {errs}, расхождений {mismatch}")
            go_back_to_list(driver)
            set_list_scroll(driver, start_scroll)
            time.sleep(2)
            progressed = True
            break

        if not progressed:
            print("\nНовых актов для обработки не осталось.")
            break

    print("\n" + "=" * 50)
    print(f"Обработано актов:  {acts_processed}")
    print(f"Всего заполнено:   {total_filled}")
    print(f"Всего ошибок:      {total_errors}")
    print(f"Всего расхождений: {total_mismatch}")
    print("=" * 50)


if __name__ == "__main__":
    main()
