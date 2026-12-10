# -*- coding: utf-8 -*-
"""
Совместная таблица кураторов для файла task.xlsx на DRM.
Запуск: streamlit run curator_task_app.py --server.address 0.0.0.0

Важно:
- Приложение должно запускаться на компьютере, который видит корпоративный SMB-ресурс.
- SMB-доступ выполняется от имени учётной записи процесса (Kerberos/Windows credentials).
- Кураторам логин не нужен. Пароль требуется только руководителю для управления блокировками.
- Первая строка листа считается строкой заголовков.
"""

from __future__ import annotations

import hashlib
import hmac
import io
import os
import re
import sqlite3
import threading
from pathlib import PureWindowsPath
from typing import Iterable

import pandas as pd
import streamlit as st
import smbclient
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries, get_column_letter

# ---------------- НАСТРОЙКИ ----------------

SMB_ROOT = r"\\sgo-fc01-r18\DRM"
RELATIVE_FOLDER = r"Владимир\Задачи"
TARGET_STEM = "task"                  # task.xlsx / task.xlsm
HEADER_ROW = 1                       # номер строки заголовков в Excel
SHEET_INDEX = 0                      # первый лист книги
DATABASE_PATH = os.path.abspath("curator_task_locks.sqlite3")

# Лучше задать переменную окружения CURATOR_MANAGER_PASSWORD.
# Например, в Linux перед запуском:
# export CURATOR_MANAGER_PASSWORD='длинный-сложный-пароль'
MANAGER_PASSWORD = os.getenv("CURATOR_MANAGER_PASSWORD", "")
APP_TITLE = "Общая таблица кураторов"

# Один процесс Streamlit на одном хосте. Блокировка защищает операции записи
# между сессиями приложения в рамках этого процесса.
WRITE_LOCK = threading.RLock()

# ---------------- SMB ----------------

def smb_folder() -> str:
    return SMB_ROOT.rstrip("\\") + "\\" + RELATIVE_FOLDER.strip("\\")

def smb_path(filename: str) -> str:
    # Не допускаем перехода в другие папки.
    if filename != os.path.basename(filename):
        raise ValueError("Недопустимое имя файла.")
    return smb_folder() + "\\" + filename

def find_task_files() -> list[str]:
    names = smbclient.listdir(smb_folder())
    found = []
    for name in names:
        stem, ext = os.path.splitext(name)
        if stem.casefold() == TARGET_STEM.casefold() and ext.lower() in (".xlsx", ".xlsm"):
            found.append(name)
    return sorted(found, key=str.casefold)

def smb_read_bytes(filename: str) -> bytes:
    with smbclient.open_file(smb_path(filename), mode="rb") as f:
        return f.read()

def smb_write_bytes(filename: str, data: bytes) -> None:
    # Запись во временный файл в той же папке, затем переименование.
    # Если сервер запрещает rename/replace, покажем ошибку и не будем скрывать её.
    target = smb_path(filename)
    temp_name = filename + ".uploading"
    temp = smb_path(temp_name)
    try:
        with smbclient.open_file(temp, mode="wb") as f:
            f.write(data)
        try:
            smbclient.replace(temp, target)
        except Exception:
            # На некоторых SMB-серверах replace может быть запрещён.
            # Удалять исходный файл автоматически опасно, поэтому оставляем
            # временный файл и сообщаем об ошибке.
            raise
    except Exception:
        raise

# ---------------- SQLITE: БЛОКИРОВКИ ----------------

def db_connect():
    con = sqlite3.connect(DATABASE_PATH, timeout=30, check_same_thread=False)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA busy_timeout=30000")
    return con

def init_db():
    with db_connect() as con:
        con.execute("""
            CREATE TABLE IF NOT EXISTS cell_locks (
                cell_address TEXT PRIMARY KEY,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                setting_key TEXT PRIMARY KEY,
                setting_value TEXT NOT NULL
            )
        """)
        con.execute("""
            INSERT OR IGNORE INTO settings(setting_key, setting_value)
            VALUES ('document_locked', '0')
        """)

def is_document_locked() -> bool:
    with db_connect() as con:
        row = con.execute(
            "SELECT setting_value FROM settings WHERE setting_key='document_locked'"
        ).fetchone()
    return bool(row and row[0] == "1")

def set_document_locked(value: bool):
    with db_connect() as con:
        con.execute(
            "UPDATE settings SET setting_value=? WHERE setting_key='document_locked'",
            ("1" if value else "0",)
        )

def get_locked_cells() -> set[str]:
    with db_connect() as con:
        rows = con.execute("SELECT cell_address FROM cell_locks").fetchall()
    return {r[0].upper() for r in rows}

def add_cell_locks(addresses: Iterable[str]):
    with db_connect() as con:
        con.executemany(
            "INSERT OR IGNORE INTO cell_locks(cell_address) VALUES (?)",
            [(a.upper(),) for a in addresses]
        )

def remove_cell_locks(addresses: Iterable[str]):
    with db_connect() as con:
        con.executemany(
            "DELETE FROM cell_locks WHERE cell_address=?",
            [(a.upper(),) for a in addresses]
        )

def expand_excel_range(value: str) -> list[str]:
    """Понимает адрес ячейки или диапазон: C7 или C7:D10."""
    value = value.strip().upper().replace("$", "")
    if not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*(?::[A-Z]{1,3}[1-9][0-9]*)?", value):
        raise ValueError("Введите адрес вроде C7 или диапазон C7:D10.")
    min_col, min_row, max_col, max_row = range_boundaries(value)
    if max_col - min_col > 100 or max_row - min_row > 5000:
        raise ValueError("Слишком большой диапазон блокировки.")
    return [
        f"{get_column_letter(col)}{row}"
        for row in range(min_row, max_row + 1)
        for col in range(min_col, max_col + 1)
    ]

# ---------------- EXCEL ----------------

def workbook_to_dataframe(data: bytes, filename: str):
    keep_vba = filename.lower().endswith(".xlsm")
    wb = load_workbook(io.BytesIO(data), data_only=False, keep_vba=keep_vba)
    ws = wb.worksheets[SHEET_INDEX]
    headers = [
        ws.cell(HEADER_ROW, col).value
        for col in range(1, ws.max_column + 1)
    ]
    while headers and headers[-1] is None:
        headers.pop()
    if not headers:
        raise ValueError(f"В строке {HEADER_ROW} не найдены заголовки столбцов.")
    # Пустые заголовки делаем временно читаемыми, но не меняем в книге без необходимости.
    names = []
    for i, header in enumerate(headers, start=1):
        names.append(str(header) if header is not None else f"Столбец_{i}")
    rows = []
    for row_num in range(HEADER_ROW + 1, ws.max_row + 1):
        values = [ws.cell(row_num, col).value for col in range(1, len(headers) + 1)]
        if any(v is not None for v in values):
            rows.append(values)
    df = pd.DataFrame(rows, columns=names)
    return wb, ws, df

def dataframe_to_workbook_bytes(wb, ws, edited_df: pd.DataFrame, filename: str) -> bytes:
    headers = [
        ws.cell(HEADER_ROW, col).value
        for col in range(1, ws.max_column + 1)
    ]
    while headers and headers[-1] is None:
        headers.pop()
    current_names = [
        str(h) if h is not None else f"Столбец_{i}"
        for i, h in enumerate(headers, start=1)
    ]
    if list(edited_df.columns) != current_names:
        raise ValueError("Изменились названия/порядок столбцов. Обновите страницу и повторите.")
    # Записываем значения в существующую сетку. Форматирование ячеек сохраняется.
    max_existing_rows = max(ws.max_row, HEADER_ROW + len(edited_df))
    for idx in range(max_existing_rows - HEADER_ROW):
        excel_row = HEADER_ROW + 1 + idx
        for col_idx in range(1, len(current_names) + 1):
            cell = ws.cell(excel_row, col_idx)
            if idx < len(edited_df):
                value = edited_df.iloc[idx, col_idx - 1]
                if pd.isna(value):
                    value = None
                # Не перезаписываем формулы, если редактор вернул их без изменений.
                if isinstance(value, str) and value.startswith("="):
                    cell.value = value
                else:
                    cell.value = value
            else:
                cell.value = None
    out = io.BytesIO()
    keep_vba = filename.lower().endswith(".xlsm")
    wb.save(out)
    return out.getvalue()

def get_changed_cells(original_df: pd.DataFrame, edited_df: pd.DataFrame) -> list[str]:
    changed = []
    max_rows = max(len(original_df), len(edited_df))
    max_cols = max(len(original_df.columns), len(edited_df.columns))
    for r in range(max_rows):
        for c in range(max_cols):
            old = original_df.iat[r, c] if r < len(original_df) and c < len(original_df.columns) else None
            new = edited_df.iat[r, c] if r < len(edited_df) and c < len(edited_df.columns) else None
            try:
                old_missing = pd.isna(old)
                new_missing = pd.isna(new)
                if isinstance(old_missing, bool) and old_missing:
                    old = None
                if isinstance(new_missing, bool) and new_missing:
                    new = None
            except Exception:
                pass
            if str(old) != str(new):
                changed.append(f"{get_column_letter(c + 1)}{HEADER_ROW + r + 1}")
    return changed

def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()

# ---------------- STREAMLIT UI ----------------

st.set_page_config(page_title=APP_TITLE, page_icon="📋", layout="wide")
init_db()

st.title("📋 " + APP_TITLE)
st.caption("Общий доступ без учётных записей кураторов. Руководитель отдельно управляет блокировками.")

if not MANAGER_PASSWORD:
    st.warning(
        "Не задан пароль руководителя. Задайте переменную окружения "
        "CURATOR_MANAGER_PASSWORD перед запуском приложения."
    )

# Проверяем папку и находим task.xlsx / task.xlsm.
try:
    files = find_task_files()
except Exception as exc:
    st.error(f"Не удалось открыть папку DRM: {exc}")
    st.info(
        "Проверьте корпоративную сеть, Kerberos ticket (klist) и права учётной записи, "
        "под которой запущен Streamlit."
    )
    st.stop()

if not files:
    st.error(
        f"В папке {RELATIVE_FOLDER} не найден файл {TARGET_STEM}.xlsx или {TARGET_STEM}.xlsm."
    )
    st.stop()

if len(files) == 1:
    selected_file = files[0]
else:
    selected_file = st.selectbox("Найдено несколько файлов task — выберите нужный", files)

try:
    remote_bytes = smb_read_bytes(selected_file)
    remote_hash = sha256(remote_bytes)
    wb, ws, original_df = workbook_to_dataframe(remote_bytes, selected_file)
except Exception as exc:
    st.error(f"Не удалось прочитать Excel-файл {selected_file}: {exc}")
    st.stop()

doc_locked = is_document_locked()
locked_cells = get_locked_cells()

c1, c2, c3 = st.columns(3)
c1.metric("Файл", selected_file)
c2.metric("Строк данных", len(original_df))
c3.metric("Заблокированных ячеек", len(locked_cells))

if doc_locked:
    st.error("🔒 Документ полностью заблокирован руководителем. Сохранение изменений отключено.")
else:
    st.success("Документ доступен для редактирования.")

st.subheader("Таблица")
st.caption(
    "Кураторы могут редактировать незаблокированные ячейки и добавлять строки. "
    "Если заблокированная ячейка изменена, сохранение всей правки будет отклонено."
)

# Показываем заблокированные адреса, чтобы сотрудники знали ограничения.
if locked_cells:
    st.info("Заблокированные ячейки: " + ", ".join(sorted(locked_cells)))

edited_df = st.data_editor(
    original_df,
    use_container_width=True,
    height=560,
    num_rows="dynamic",
    key=f"task_editor_{remote_hash[:12]}",
    disabled=doc_locked,
)

save_col, refresh_col = st.columns([1, 1])
with save_col:
    save_clicked = st.button(
        "💾 Сохранить изменения в DRM",
        type="primary",
        disabled=doc_locked,
        use_container_width=True,
    )
with refresh_col:
    if st.button("↻ Обновить из DRM", use_container_width=True):
        st.rerun()

if save_clicked:
    with WRITE_LOCK:
        try:
            # Повторно читаем исходник непосредственно перед сохранением:
            # если другой сотрудник уже сохранил файл, не перезаписываем его.
            latest_bytes = smb_read_bytes(selected_file)
            if sha256(latest_bytes) != remote_hash:
                st.error(
                    "Файл в DRM изменился после загрузки таблицы. Ваши изменения не записаны, "
                    "чтобы не затереть работу другого сотрудника. Нажмите «Обновить из DRM» "
                    "и внесите правки заново."
                )
            elif is_document_locked():
                st.error("Руководитель заблокировал документ. Сохранение отменено.")
            else:
                latest_wb, latest_ws, latest_df = workbook_to_dataframe(latest_bytes, selected_file)
                changed = get_changed_cells(original_df, edited_df)
                currently_locked = get_locked_cells()
                blocked = sorted(set(changed) & currently_locked)
                if blocked:
                    st.error(
                        "Изменены заблокированные ячейки: " + ", ".join(blocked) +
                        ". Исправьте эти ячейки и повторите сохранение."
                    )
                else:
                    new_bytes = dataframe_to_workbook_bytes(
                        latest_wb, latest_ws, edited_df, selected_file
                    )
                    # Последняя проверка блокировки перед записью.
                    if is_document_locked():
                        st.error("Документ был заблокирован руководителем. Сохранение отменено.")
                    else:
                        smb_write_bytes(selected_file, new_bytes)
                        st.success("Изменения сохранены в DRM.")
                        st.rerun()
        except Exception as exc:
            st.error(f"Ошибка сохранения: {exc}")

# Добавление столбца — отдельное действие. Существующие данные и стили сохраняются.
st.divider()
st.subheader("Добавить столбец")
with st.form("add_column_form"):
    new_column_name = st.text_input("Название нового столбца")
    add_column_clicked = st.form_submit_button(
        "Добавить столбец",
        disabled=doc_locked,
    )

if add_column_clicked:
    name = new_column_name.strip()
    if not name:
        st.warning("Введите название столбца.")
    elif name in [str(c) for c in original_df.columns]:
        st.warning("Столбец с таким названием уже существует.")
    else:
        with WRITE_LOCK:
            try:
                latest = smb_read_bytes(selected_file)
                if sha256(latest) != remote_hash:
                    st.error("Файл изменился. Обновите страницу и повторите.")
                elif is_document_locked():
                    st.error("Документ заблокирован руководителем.")
                else:
                    add_wb, add_ws, _ = workbook_to_dataframe(latest, selected_file)
                    next_col = add_ws.max_column + 1
                    add_ws.cell(HEADER_ROW, next_col).value = name
                    out = io.BytesIO()
                    add_wb.save(out)
                    smb_write_bytes(selected_file, out.getvalue())
                    st.success(f"Добавлен столбец «{name}».")
                    st.rerun()
            except Exception as exc:
                st.error(f"Не удалось добавить столбец: {exc}")

# ---------------- ПАНЕЛЬ РУКОВОДИТЕЛЯ ----------------

st.divider()
with st.expander("🔐 Панель руководителя — управление блокировками", expanded=False):
    if "manager_authenticated" not in st.session_state:
        st.session_state["manager_authenticated"] = False

    if not st.session_state["manager_authenticated"]:
        manager_password_input = st.text_input(
            "Пароль руководителя",
            type="password",
            key="manager_password_input",
        )
        if st.button("Войти в панель руководителя"):
            if MANAGER_PASSWORD and hmac.compare_digest(
                manager_password_input, MANAGER_PASSWORD
            ):
                st.session_state["manager_authenticated"] = True
                st.success("Доступ руководителя открыт.")
                st.rerun()
            else:
                st.error("Неверный пароль или пароль не настроен.")
    else:
        st.success("Вы вошли в панель руководителя.")
        if st.button("Выйти из панели руководителя"):
            st.session_state["manager_authenticated"] = False
            st.rerun()

        current_doc_lock = is_document_locked()
        if current_doc_lock:
            st.error("Документ сейчас полностью заблокирован.")
            if st.button("🔓 Разблокировать весь документ"):
                set_document_locked(False)
                st.success("Документ разблокирован.")
                st.rerun()
        else:
            st.success("Документ сейчас доступен.")
            if st.button("🔒 Заблокировать весь документ"):
                set_document_locked(True)
                st.success("Весь документ заблокирован.")
                st.rerun()

        st.markdown("**Блокировка ячеек или диапазонов**")
        st.caption("Примеры: C7 — одна ячейка; C7:D10 — диапазон ячеек.")
        address_input = st.text_input("Адрес ячейки / диапазона", key="lock_address_input")
        lock_a, lock_b = st.columns(2)
        with lock_a:
            if st.button("Заблокировать диапазон"):
                try:
                    addresses = expand_excel_range(address_input)
                    add_cell_locks(addresses)
                    st.success(f"Заблокировано ячеек: {len(addresses)}.")
                    st.rerun()
                except Exception as exc:
                    st.error(str(exc))
        with lock_b:
            if st.button("Снять блокировку диапазона"):
                try:
                    addresses = expand_excel_range(address_input)
                    remove_cell_locks(addresses)
                    st.success(f"Снята блокировка ячеек: {len(addresses)}.")
                    st.rerun()
                except Exception as exc:
                    st.error(str(exc))

        current_locks = sorted(get_locked_cells())
        st.markdown("**Текущие заблокированные ячейки**")
        if current_locks:
            st.write(", ".join(current_locks))
            if st.button("Снять все блокировки ячеек"):
                remove_cell_locks(current_locks)
                st.success("Все блокировки ячеек сняты.")
                st.rerun()
        else:
            st.caption("Заблокированных ячеек нет.")

        st.caption(
            "Блокировки хранятся в локальной SQLite-базе на компьютере, где запущено приложение. "
            "Не удаляйте файл curator_task_locks.sqlite3, иначе настройки блокировок пропадут."
        )

st.caption(
    "Для корректной совместной работы запускайте только один экземпляр приложения на одном "
    "постоянно включённом компьютере. Не редактируйте task.xlsx напрямую в Р7 одновременно "
    "с работой через это приложение."
)
