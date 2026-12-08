from __future__ import annotations

import io
import re
import uuid
from pathlib import PurePosixPath
from typing import Any

import pandas as pd
import streamlit as st

APP_TITLE = "VPR"

# Сетевые ресурсы. Доступ предоставляется учетной записью, под которой запущен Streamlit.
SHARES = {
    "INBOX": r"\\SGO-DFS01.go.rshbank.ru\DFSRoot",
    "DRM": r"\\sgo-fc01-r18\DRM",
}

# INBOX в интерфейсе открывает корень DFSRoot.
# Внутри пользователь выбирает папку INBOX или OTHER (и другие доступные каталоги).
RESOURCE_ALIASES = {
    "DRM": ("DRM", ""),
    # INBOX и OTHER — соседние папки внутри DFSRoot, а не одна внутри другой.
    "INBOX": ("INBOX", "INBOX"),
    "OTHER": ("INBOX", "OTHER"),
}

def resource_path(resource: str, relative: str = "") -> str:
    """Преобразует отображаемый ресурс в реальный SMB-путь."""
    if resource not in RESOURCE_ALIASES:
        raise ValueError(f"Неизвестный ресурс: {resource}")
    physical, prefix = RESOURCE_ALIASES[resource]
    parts = [x.strip("\\/") for x in (prefix, relative) if x and x.strip("\\/")]
    suffix = "\\".join(parts)
    return SHARES[physical].rstrip("\\") + ("\\" + suffix if suffix else "")


st.set_page_config(page_title=APP_TITLE, page_icon="📊", layout="wide")
st.title("📊 VPR")
st.caption("Объединение Excel-файлов, несколько операций ВПР и проверка наличия записей.")

# ---------------- SMB / Kerberos ----------------
def smb_module():
    try:
        import smbclient
        return smbclient
    except Exception as exc:
        raise RuntimeError(
            "Не установлен пакет smbprotocol. Установите зависимости из requirements.txt."
        ) from exc

def smb_ready():
    """Проверяет доступ к корням. Kerberos ticket должен быть получен на сервере приложения."""
    smb = smb_module()
    available = []
    errors = {}
    for name, unc in SHARES.items():
        try:
            smb.listdir(unc)
            available.append(name)
        except Exception as exc:
            errors[name] = str(exc)
    return available, errors

def normalize_child(parent: str, child: str) -> str:
    if child in ("", ".", "..") or "\\" in child or "/" in child:
        raise ValueError("Недопустимое имя элемента каталога.")
    return parent.rstrip("\\") + "\\" + child

def list_dir(resource: str, relative: str = ""):
    smb = smb_module()
    path = resource_path(resource, relative)
    entries = []
    for name in smb.listdir(path):
        if name in (".", ".."):
            continue
        full = path.rstrip("\\") + "\\" + name
        try:
            stt = smb.stat(full)
            is_dir = bool(getattr(stt, "st_mode", 0) & 0o040000)
        except Exception:
            # smbclient.stat возвращает атрибуты файла; проверяем listdir как запасной вариант.
            try:
                smb.listdir(full)
                is_dir = True
            except Exception:
                is_dir = False
        entries.append({"name": name, "is_dir": is_dir})
    return sorted(entries, key=lambda x: (not x["is_dir"], x["name"].casefold()))

def smb_read(resource: str, relative_file: str) -> bytes:
    smb = smb_module()
    path = resource_path(resource, relative_file)
    with smb.open_file(path, mode="rb") as f:
        return f.read()

def smb_write(resource: str, relative_file: str, data: bytes, overwrite: bool):
    smb = smb_module()
    path = resource_path(resource, relative_file)
    # Не открываем файл на запись, если он уже существует и замену не подтвердили.
    try:
        smb.stat(path)
        exists = True
    except Exception:
        exists = False
    if exists and not overwrite:
        raise FileExistsError(relative_file)
    with smb.open_file(path, mode="wb") as f:
        f.write(data)

def resource_browser(key: str, label: str, allow_multiple: bool = True):
    st.subheader(label)
    resource = st.selectbox("Ресурс", ["DRM", "INBOX", "OTHER"], key=f"{key}_resource")
    folder_key = f"{key}_folder"
    last_resource_key = f"{key}_last_resource"
    if st.session_state.get(last_resource_key) != resource:
        st.session_state[folder_key] = ""
        st.session_state.pop(f"{key}_open_folder", None)
        st.session_state.pop(f"{key}_files", None)
        st.session_state[last_resource_key] = resource
    st.session_state.setdefault(folder_key, "")
    current = st.session_state[folder_key]

    c1, c2 = st.columns([1, 4])
    with c1:
        if st.button("⬆ На уровень выше", key=f"{key}_up", disabled=not current):
            st.session_state[folder_key] = "\\".join(current.split("\\")[:-1])
            st.rerun()
    with c2:
        base_label = {"DRM": "(корень DRM)", "INBOX": "(папка INBOX внутри DFSRoot)", "OTHER": "(папка OTHER внутри DFSRoot)"}[resource]
        st.caption("Путь: " + base_label + ("\\" + current if current else ""))

    try:
        entries = list_dir(resource, current)
    except Exception as exc:
        st.error(f"Не удалось прочитать каталог {resource}: {exc}")
        st.info("Проверьте Kerberos ticket, сетевой маршрут и права учетной записи Streamlit.")
        return resource, current, []

    folders = [e for e in entries if e["is_dir"]]
    files = [e for e in entries if not e["is_dir"] and e["name"].lower().endswith((".xlsx", ".xls", ".xlsm", ".csv"))]

    if folders:
        chosen_folder = st.selectbox(
            "Открыть папку", ["— выберите папку —"] + [f["name"] for f in folders],
            key=f"{key}_open_folder"
        )
        if chosen_folder != "— выберите папку —":
            if st.button("Открыть выбранную папку", key=f"{key}_open_btn"):
                st.session_state[folder_key] = (current + "\\" if current else "") + chosen_folder
                st.rerun()
    else:
        st.caption("Вложенных папок в этом каталоге не найдено.")

    if not files:
        st.caption("Excel/CSV-файлы в текущей папке не найдены.")
        return resource, current, []

    selected_names = st.multiselect(
        "Выберите файл(ы)",
        [f["name"] for f in files],
        key=f"{key}_files",
    )
    selected = [
        ((current + "\\" if current else "") + name, name)
        for name in selected_names
    ]
    return resource, current, selected

# ---------------- Data loading ----------------
def read_table(data: bytes, filename: str, sheet_name: str | int = 0, first_data_row: int = 2) -> pd.DataFrame:
    """Читает таблицу: строка заголовков находится непосредственно перед первой строкой данных."""
    if first_data_row < 2:
        raise ValueError("Первая строка данных должна быть не раньше второй строки файла.")
    header_row = first_data_row - 2  # pandas использует нумерацию с нуля
    name = filename.lower()
    bio = io.BytesIO(data)
    if name.endswith(".csv"):
        last_error = None
        for enc in ("utf-8-sig", "cp1251", "utf-8"):
            try:
                bio.seek(0)
                return pd.read_csv(bio, header=header_row, encoding=enc, sep=None, engine="python")
            except UnicodeDecodeError as exc:
                last_error = exc
        raise ValueError(f"Не удалось определить кодировку CSV: {filename}") from last_error
    return pd.read_excel(bio, sheet_name=sheet_name, header=header_row)


def remove_repeated_header_rows(df: pd.DataFrame) -> pd.DataFrame:
    """Удаляет строки внутри файлов, которые полностью повторяют строку названий столбцов."""
    if df.empty or len(df.columns) == 0:
        return df
    normalized_headers = [str(c).strip().casefold() for c in df.columns]
    def is_repeated_header(row) -> bool:
        values = ["" if pd.isna(v) else str(v).strip().casefold() for v in row.tolist()]
        return values == normalized_headers
    mask = df.apply(is_repeated_header, axis=1)
    return df.loc[~mask].reset_index(drop=True)


def load_sources(sources: list[dict], first_data_row: int, sheet_name: str | int,
                 drop_repeated_headers: bool = True):
    """Загружает пакет файлов и объединяет их; повторные строки шапки можно удалить."""
    frames, errors = [], []
    for source in sources:
        resource, relative, filename = source["resource"], source["relative"], source["filename"]
        try:
            df = read_table(smb_read(resource, relative), filename, sheet_name, first_data_row)
            if drop_repeated_headers:
                df = remove_repeated_header_rows(df)
            df["__ИсточникФайла"] = f"{resource}:{relative}"
            frames.append(df)
        except Exception as exc:
            errors.append(f"{resource}:{relative}: {exc}")
    for msg in errors:
        st.warning(msg)
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, ignore_index=True, sort=False)


def stage_selected_files(batch_key: str, resource: str, selected: list[tuple[str, str]]):
    """Добавляет выбранные файлы в накопительный пакет, не ограничивая одной папкой."""
    st.session_state.setdefault(batch_key, [])
    existing = {(x["resource"], x["relative"]) for x in st.session_state[batch_key]}
    added = 0
    for relative, filename in selected:
        identity = (resource, relative)
        if identity not in existing:
            st.session_state[batch_key].append({
                "resource": resource, "relative": relative, "filename": filename
            })
            existing.add(identity)
            added += 1
    return added

def safe_col(df: pd.DataFrame, col: str):
    if col not in df.columns:
        raise ValueError(f"Столбец «{col}» не найден.")
    return df[col]

# ---------------- Нормализация ИНН ----------------
def normalize_inn(series: pd.Series, mode: str = "Не изменять") -> pd.Series:
    """Оставляет только цифры; при выборе длины дополняет короткие значения нулями слева."""
    if mode == "Не изменять":
        return series.fillna("").astype(str).str.strip()

    def as_text(value):
        if pd.isna(value):
            return ""
        if isinstance(value, (int,)) or (isinstance(value, float) and value.is_integer()):
            return str(int(value))
        return str(value)

    digits = series.map(as_text).astype(str).str.replace(r"\D+", "", regex=True)
    if mode == "10 знаков":
        return digits.where(digits.eq("") | digits.str.len().ge(10), digits.str.zfill(10))
    if mode == "12 знаков":
        return digits.where(digits.eq("") | digits.str.len().ge(12), digits.str.zfill(12))
    return digits


def key_normalize(series: pd.Series) -> pd.Series:
    return series.fillna("").astype(str).str.strip()

def prepare_lookup_reference(
    ref: pd.DataFrame,
    ref_key: str,
    filter_col: str | None = None,
    filter_op: str = "Равно",
    filter_value: str = "",
    duplicate_mode: str = "Первое совпадение",
    date_col: str | None = None,
    date_order: str = "Сначала самая поздняя дата",
    inn_mode: str = "Не изменять",
) -> pd.DataFrame:
    """Фильтрует справочник и выбирает одну строку на ключ по заданному правилу."""
    if ref_key not in ref.columns:
        raise ValueError("Ключевой столбец не найден в справочнике.")
    prepared = ref.copy()

    if filter_col and filter_op != "Без фильтра":
        if filter_col not in prepared.columns:
            raise ValueError("Столбец фильтра не найден.")
        values = prepared[filter_col]
        text_values = values.fillna("").astype(str).str.strip()
        target = str(filter_value).strip()
        if filter_op == "Равно":
            mask = text_values.str.casefold() == target.casefold()
        elif filter_op == "Не равно":
            mask = text_values.str.casefold() != target.casefold()
        elif filter_op == "Содержит":
            mask = text_values.str.contains(re.escape(target), case=False, na=False)
        elif filter_op == "Не содержит":
            mask = ~text_values.str.contains(re.escape(target), case=False, na=False)
        elif filter_op == "Пусто":
            mask = text_values.eq("")
        elif filter_op == "Не пусто":
            mask = text_values.ne("")
        else:
            mask = pd.Series(True, index=prepared.index)
        prepared = prepared.loc[mask].copy()

    prepared["__join_key"] = key_normalize(normalize_inn(prepared[ref_key], inn_mode))
    prepared = prepared.loc[prepared["__join_key"].ne("")].copy()

    if duplicate_mode == "Последнее совпадение":
        prepared = prepared.drop_duplicates("__join_key", keep="last")
    elif duplicate_mode in ("По самой ранней дате", "По самой поздней дате"):
        if not date_col or date_col not in prepared.columns:
            raise ValueError("Для выбора по дате укажите столбец с датой.")
        prepared["__parsed_date"] = pd.to_datetime(prepared[date_col], errors="coerce", dayfirst=True)
        ascending = duplicate_mode == "По самой ранней дате"
        prepared = prepared.sort_values(
            ["__parsed_date"], ascending=ascending, na_position="last", kind="stable"
        )
        prepared = prepared.drop_duplicates("__join_key", keep="first")
        prepared = prepared.drop(columns=["__parsed_date"])
    else:
        prepared = prepared.drop_duplicates("__join_key", keep="first")

    return prepared


def apply_lookup(main: pd.DataFrame, ref: pd.DataFrame, main_key: str, ref_key: str,
                 return_cols: list[str], prefix: str = "",
                 filter_col: str | None = None, filter_op: str = "Без фильтра",
                 filter_value: str = "", duplicate_mode: str = "Первое совпадение",
                 date_col: str | None = None,
                 main_inn_mode: str = "Не изменять",
                 ref_inn_mode: str = "Не изменять",
                 add_presence_flag: bool = False,
                 flag_col_name: str = "Есть_в_справочнике") -> pd.DataFrame:
    if main_key not in main.columns or ref_key not in ref.columns:
        raise ValueError("Не найден выбранный ключевой столбец.")
    flag_col_name = str(flag_col_name).strip() or "Есть_в_справочнике"
    if not return_cols and not add_presence_flag:
        raise ValueError("Выберите столбцы для добавления или включите флаг наличия.")
    if add_presence_flag and flag_col_name in main.columns:
        raise ValueError(f"Столбец флага «{flag_col_name}» уже существует. Укажите другое имя.")

    right = prepare_lookup_reference(
        ref, ref_key, filter_col, filter_op, filter_value,
        duplicate_mode, date_col, inn_mode=ref_inn_mode
    )
    right = right[[ref_key, "__join_key"] + return_cols].copy()
    rename = {c: f"{prefix}{c}" if prefix else c for c in return_cols}
    right = right.rename(columns=rename).drop(columns=[ref_key])
    if add_presence_flag:
        right[flag_col_name] = 1
    # Не допускаем незаметной перезаписи ранее полученных столбцов при цепочке ВПР.
    collisions = [c for c in right.columns if c in main.columns]
    if collisions:
        raise ValueError(
            "Такие столбцы уже есть в основной таблице: " + ", ".join(map(str, collisions)) +
            ". Укажите уникальный префикс для этой операции ВПР."
        )

    left = main.copy()
    left["__join_key"] = key_normalize(normalize_inn(left[main_key], main_inn_mode))
    # left merge сохраняет все строки основной таблицы и их исходную последовательность.
    result = left.merge(right, on="__join_key", how="left", sort=False)
    if add_presence_flag:
        result[flag_col_name] = result[flag_col_name].fillna(0).astype("int8")
    return result.drop(columns=["__join_key"])

# ---------------- UI ----------------
tabs = st.tabs(["1. Основной файл", "2. Справочники", "3. Настройка ВПР", "4. Готовый результат"])

with tabs[0]:
    st.header("Шаг 1. Загрузите основную таблицу")
    st.write("Выберите ресурс DRM, INBOX или OTHER. Папки INBOX и OTHER расположены на одном уровне внутри DFSRoot.")
    main_resource, main_folder, main_files = resource_browser("main", "Источник основной таблицы")
    st.session_state.setdefault("main_batch", [])
    c_add, c_clear = st.columns(2)
    with c_add:
        if st.button("➕ Добавить выбранные файлы в пакет основной таблицы", disabled=not main_files):
            n = stage_selected_files("main_batch", main_resource, main_files)
            st.success(f"Добавлено файлов: {n}. Можно перейти в другую папку или ресурс и добавить ещё.")
    with c_clear:
        if st.button("Очистить пакет основной таблицы"):
            st.session_state["main_batch"] = []
            st.session_state.pop("main_df", None)
            st.session_state.pop("work_df", None)
            st.rerun()

    batch = st.session_state["main_batch"]
    st.markdown(f"**Файлов в пакете: {len(batch)}**")
    if batch:
        st.dataframe(pd.DataFrame([{"Ресурс": x["resource"], "Файл": x["relative"]} for x in batch]),
                     hide_index=True, use_container_width=True)
    main_first_data = st.number_input(
        "Первая строка данных в каждом файле (номер строки Excel)",
        min_value=2, value=5, step=1, key="main_first_data",
        help="Например, если первые 3 строки пустые, в строке 4 находятся заголовки, а данные начинаются со строки 5 — укажите 5. Заголовки возьмутся из строки 4."
    )
    main_drop_headers = st.checkbox(
        "Удалять повторные строки заголовков при объединении",
        value=True, key="main_drop_headers",
        help="Если в середине файла повторяется строка с названиями столбцов, она не попадёт в итоговую таблицу."
    )
    main_sheet = st.text_input("Лист Excel (имя или номер; для первого листа оставьте 0)", value="0", key="main_sheet")
    if st.button("Объединить пакет в основную таблицу", type="primary", disabled=not batch):
        sheet: Any = int(main_sheet) if main_sheet.isdigit() else main_sheet
        merged = load_sources(batch, int(main_first_data), sheet, main_drop_headers)
        st.session_state["main_df"] = merged
        st.session_state["work_df"] = merged.copy()
        st.session_state["lookup_history"] = []
        st.success(f"Объединено строк: {len(merged):,}; файлов: {len(batch)}")
    if "main_df" in st.session_state:
        st.dataframe(st.session_state["main_df"].head(100), use_container_width=True)

with tabs[1]:
    st.header("Шаг 2. Загрузите справочники")
    st.write("Каждый справочник формируется из своего пакета файлов. Можно добавлять файлы из DRM, INBOX или OTHER. Папки INBOX и OTHER расположены на одном уровне внутри DFSRoot.")
    ref_resource, ref_folder, ref_files = resource_browser("ref", "Источник справочника")
    st.session_state.setdefault("ref_batch", [])
    c_add, c_clear = st.columns(2)
    with c_add:
        if st.button("➕ Добавить выбранные файлы в пакет справочника", disabled=not ref_files):
            n = stage_selected_files("ref_batch", ref_resource, ref_files)
            st.success(f"Добавлено файлов: {n}. Можно выбрать файлы в другой папке/ресурсе.")
    with c_clear:
        if st.button("Очистить пакет справочника"):
            st.session_state["ref_batch"] = []
            st.rerun()
    batch = st.session_state["ref_batch"]
    st.markdown(f"**Файлов в пакете справочника: {len(batch)}**")
    if batch:
        st.dataframe(pd.DataFrame([{"Ресурс": x["resource"], "Файл": x["relative"]} for x in batch]),
                     hide_index=True, use_container_width=True)
    ref_first_data = st.number_input(
        "Первая строка данных в каждом файле справочника",
        min_value=2, value=5, step=1, key="ref_first_data",
        help="Например, если первые 3 строки пустые, заголовки в строке 4, данные начинаются со строки 5 — укажите 5."
    )
    ref_drop_headers = st.checkbox(
        "Удалять повторные строки заголовков при объединении справочника",
        value=True, key="ref_drop_headers",
        help="Повторная строка названий столбцов будет удалена из объединённого справочника."
    )
    ref_sheet = st.text_input("Лист справочника (имя или номер; 0 — первый)", value="0", key="ref_sheet")
    ref_name_input = st.text_input("Название объединённого справочника", value="Справочник")
    if st.button("Объединить пакет и сохранить как справочник", disabled=not batch):
        sheet: Any = int(ref_sheet) if ref_sheet.isdigit() else ref_sheet
        loaded = load_sources(batch, int(ref_first_data), sheet, ref_drop_headers)
        st.session_state.setdefault("ref_dfs", {})
        name = ref_name_input.strip() or f"Справочник {len(st.session_state['ref_dfs'])+1}"
        if name in st.session_state["ref_dfs"]:
            st.error(f"Справочник «{name}» уже существует. Укажите другое название.")
        else:
            st.session_state["ref_dfs"][name] = loaded
            st.success(f"Справочник «{name}» объединён: {len(loaded):,} строк.")
    for ref_name, ref_df in st.session_state.get("ref_dfs", {}).items():
        with st.expander(f"{ref_name}: {len(ref_df)} строк"):
            st.dataframe(ref_df.head(50), use_container_width=True)
            if st.button(f"Удалить {ref_name}", key=f"delete_ref_{ref_name}"):
                del st.session_state["ref_dfs"][ref_name]
                st.rerun()

with tabs[2]:
    st.header("Шаг 3. Настройте и выполните ВПР")
    st.info("Выберите ключевые столбцы. Если в них ИНН записаны по-разному, включите приведение к 10 или 12 знакам для каждой стороны отдельно.")
    if "main_df" not in st.session_state or st.session_state["main_df"].empty:
        st.info("Сначала загрузите и объедините основную таблицу на вкладке 1.")
    else:
        # Рабочая таблица сохраняется между перерисовками Streamlit.
        if "work_df" not in st.session_state:
            st.session_state["work_df"] = st.session_state["main_df"].copy()
        df = st.session_state["work_df"].copy()
        if st.button("↩ Начать ВПР заново с исходной основной таблицей"):
            st.session_state["work_df"] = st.session_state["main_df"].copy()
            st.session_state["lookup_history"] = []
            st.rerun()

        # Никаких пользовательских формул: только настройка ИНН внутри каждой операции ВПР.

        st.subheader("Добавление операций ВПР")
        st.caption("Каждый новый ВПР выполняется поверх результата предыдущего. Можно выполнить сколько угодно операций, используя разные справочники.")
        refs = st.session_state.get("ref_dfs", {})
        if not refs:
            st.info("Сначала загрузите один или несколько справочников на вкладке 2.")
        else:
            if st.session_state.get("lookup_history"):
                st.markdown("**Уже выполненные операции:**")
                for i, item in enumerate(st.session_state["lookup_history"], 1):
                    st.write(f"{i}. {item}")
            with st.expander("Добавить следующую операцию ВПР", expanded=True):
                ref_name = st.selectbox("Справочник для этой операции", list(refs.keys()), key="lookup_ref_name")
                ref_df = refs[ref_name]
                if not ref_df.empty:
                    c1, c2 = st.columns(2)
                    with c1:
                        main_key = st.selectbox("Столбец поиска в текущей основной таблице", list(df.columns), key="lookup_main_key")
                    with c2:
                        ref_key = st.selectbox("Ключевой столбец справочника", list(ref_df.columns), key="lookup_ref_key")
                    st.markdown("**Приведение ИНН перед поиском**")
                    inn_options = ["Не изменять", "10 знаков", "12 знаков"]
                    c3, c4 = st.columns(2)
                    with c3:
                        main_inn_mode = st.selectbox("Основная таблица", inn_options, key="lookup_main_inn_mode",
                                                     help="Удаляет все символы, кроме цифр. Короткий ИНН дополняет нулями слева.")
                    with c4:
                        ref_inn_mode = st.selectbox("Справочник", inn_options, key="lookup_ref_inn_mode",
                                                    help="Такая же обработка ключа в выбранном справочнике.")
                    return_cols = st.multiselect("Какие столбцы добавить из справочника", [c for c in ref_df.columns if c != ref_key], key="lookup_return_cols")
                    prefix = st.text_input("Префикс новых столбцов (чтобы не было одинаковых названий)", value=f"{ref_name}_", key="lookup_prefix")
                    st.markdown("**Флаг наличия записи в справочнике**")
                    add_presence_flag = st.checkbox(
                        "Добавить отдельный столбец с признаком 1/0",
                        value=False,
                        key="lookup_add_presence_flag",
                        help="1 — ключ найден в выбранном справочнике; 0 — совпадения нет. Флаг можно добавить даже без возврата других столбцов."
                    )
                    flag_col_name = st.text_input(
                        "Название столбца флага",
                        value=f"Есть_{ref_name}",
                        key="lookup_flag_col_name",
                        disabled=not add_presence_flag
                    )

                    duplicate_mode = st.selectbox(
                        "Если в справочнике несколько одинаковых ИНН",
                        ["Первое совпадение", "Последнее совпадение"],
                        key="lookup_duplicate_mode"
                    )
                    filter_col, filter_op, filter_value, date_col = None, "Без фильтра", "", None
                    if st.button("Выполнить и добавить этот ВПР", type="primary"):
                        try:
                            updated = apply_lookup(
                                df, ref_df, main_key, ref_key, return_cols, prefix,
                                filter_col, filter_op, filter_value, duplicate_mode, date_col,
                                main_inn_mode=main_inn_mode, ref_inn_mode=ref_inn_mode,
                                add_presence_flag=add_presence_flag,
                                flag_col_name=flag_col_name
                            )
                            st.session_state["work_df"] = updated
                            st.session_state.setdefault("lookup_history", []).append(
                                f"{ref_name}: {main_key} → {ref_key}; ИНН: основная — {main_inn_mode}, справочник — {ref_inn_mode}; добавлены: {', '.join(map(str, return_cols)) or 'нет'}; флаг: {flag_col_name if add_presence_flag else 'нет'}"
                            )
                            st.success("ВПР выполнен. Следующий ВПР будет работать с обновлённой таблицей.")
                            st.rerun()
                        except Exception as exc:
                            st.error(str(exc))
        st.subheader("Текущая таблица после выполненных шагов")
        st.dataframe(st.session_state.get("work_df", df).head(100), use_container_width=True)

with tabs[3]:
    st.header("Шаг 4. Проверьте и сохраните результат")
    result = st.session_state.get("work_df", st.session_state.get("main_df"))
    if result is None or result.empty:
        st.info("Итоговая таблица пока не сформирована.")
    else:
        st.write(f"Итог: **{len(result):,} строк**, **{len(result.columns)} столбцов**")
        st.dataframe(result, use_container_width=True, height=420)
        out = io.BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            result.to_excel(writer, index=False, sheet_name="Результат")
        xlsx_data = out.getvalue()
        filename = st.text_input("Имя итогового файла", value="VPR.xlsx")
        st.download_button("⬇ Скачать Excel", data=xlsx_data, file_name=filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        st.divider()
        st.subheader("Сохранить в сетевую папку")
        target_resource = st.selectbox("Ресурс для сохранения", ["DRM", "INBOX", "OTHER"], key="target_resource")
        target_folder = st.text_input("Путь внутри ресурса (оставьте пустым для корня)", key="target_folder")
        conflict = st.radio(
            "Если файл с таким именем уже существует",
            ["Спросить при сохранении", "Сохранить под новым именем", "Заменить существующий файл"],
            index=0
        )
        if st.button("Сохранить в сетевую папку", type="primary"):
            clean_name = filename.strip().replace("/", "_").replace("\\", "_")
            if not clean_name.lower().endswith(".xlsx"):
                clean_name += ".xlsx"
            rel = (target_folder.strip("\\/") + "\\" if target_folder.strip("\\/") else "") + clean_name
            try:
                smb = smb_module()
                full = resource_path(target_resource, rel)
                try:
                    smb.stat(full); exists = True
                except Exception:
                    exists = False
                overwrite = False
                if exists and conflict == "Спросить при сохранении":
                    st.session_state["pending_save"] = {"resource": target_resource, "rel": rel, "data": xlsx_data}
                    st.warning("Файл с таким именем уже существует. Выберите действие ниже.")
                elif exists and conflict == "Сохранить под новым именем":
                    stem, ext = rel.rsplit(".", 1)
                    candidate = f"{stem}_{uuid.uuid4().hex[:6]}.{ext}"
                    smb_write(target_resource, candidate, xlsx_data, overwrite=False)
                    st.success(f"Сохранено под новым именем: {candidate}")
                else:
                    smb_write(target_resource, rel, xlsx_data, overwrite=exists)
                    st.success(f"Файл сохранён: {rel}")
            except Exception as exc:
                st.error(f"Не удалось сохранить файл: {exc}")

        pending = st.session_state.get("pending_save")
        if pending:
            st.warning(f"Файл уже существует: {pending['rel']}")
            ca, cb = st.columns(2)
            with ca:
                if st.button("Заменить существующий файл", type="primary"):
                    try:
                        smb_write(pending["resource"], pending["rel"], pending["data"], overwrite=True)
                        st.session_state.pop("pending_save", None)
                        st.success("Файл заменён.")
                    except Exception as exc:
                        st.error(str(exc))
            with cb:
                if st.button("Сохранить под новым именем"):
                    try:
                        stem, ext = pending["rel"].rsplit(".", 1)
                        candidate = f"{stem}_{uuid.uuid4().hex[:6]}.{ext}"
                        smb_write(pending["resource"], candidate, pending["data"], overwrite=False)
                        st.session_state.pop("pending_save", None)
                        st.success(f"Сохранено: {candidate}")
                    except Exception as exc:
                        st.error(str(exc))

st.sidebar.header("Подключение")
st.sidebar.caption("Для SMB-доступа Streamlit должен работать в корпоративной сети от учетной записи с Kerberos ticket. INBOX и OTHER — соседние папки внутри DFSRoot.")
if st.sidebar.button("Проверить доступ к DRM и INBOX"):
    with st.spinner("Проверка сетевых ресурсов..."):
        ok, errs = smb_ready()
    for r in ok:
        st.sidebar.success(f"{r}: доступ есть")
    for r, err in errs.items():
        st.sidebar.error(f"{r}: {err}")
st.sidebar.code("klist\nkinit -kt /путь/к/keytab principal@REALM", language="bash")
st.sidebar.caption("Команды выполняются на сервере, где запущено приложение. Не храните пароль или keytab в исходном коде.")
