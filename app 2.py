import io
import re
import hashlib
from pathlib import Path

import pandas as pd
import streamlit as st


st.set_page_config(
    page_title="Умный ВПР 2.0",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Умный ВПР 2.0")
st.caption("Сопоставление Excel/CSV-файлов, предпросмотр и выгрузка результата")


# ---------- Чтение файлов ----------

@st.cache_data(show_spinner=False, max_entries=4)
def get_sheet_names(file_bytes: bytes, file_name: str):
    if file_name.lower().endswith(".csv"):
        return ["CSV"]
    excel = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    return excel.sheet_names


@st.cache_data(show_spinner=False, max_entries=4)
def load_table(file_bytes: bytes, file_name: str, sheet_name: str):
    """Читает выбранный лист целиком. Предпросмотр ограничивается отдельно."""
    if file_name.lower().endswith(".csv"):
        return pd.read_csv(
            io.BytesIO(file_bytes),
            dtype=object,
            low_memory=False,
            encoding="utf-8-sig",
        )
    return pd.read_excel(
        io.BytesIO(file_bytes),
        sheet_name=sheet_name,
        dtype=object,
        engine="openpyxl",
    )


def unique_column_names(columns):
    """Убирает пустые и повторяющиеся заголовки."""
    result = []
    counts = {}
    for i, col in enumerate(columns):
        name = str(col).strip()
        if not name or name.lower() == "nan":
            name = f"Без_названия_{i + 1}"
        if name in counts:
            counts[name] += 1
            name = f"{name}_{counts[name]}"
        else:
            counts[name] = 0
        result.append(name)
    return result


def make_key(value, ignore_case=True, trim_spaces=True):
    """Приводит ключи к сопоставимому текстовому виду."""
    if pd.isna(value):
        return None

    # Не превращаем пустые строки в ключи
    value = str(value)
    if trim_spaces:
        value = value.strip()
    if not value:
        return None

    # Excel иногда возвращает целые числа как 123.0
    if re.fullmatch(r"-?\d+\.0", value):
        value = value[:-2]

    if ignore_case:
        value = value.casefold()
    return value


def preview_table(df, label, key_prefix):
    st.markdown(f"**{label}**")
    st.caption(f"Строк: {len(df):,} · Столбцов: {len(df.columns):,}")

    c1, c2 = st.columns(2)
    with c1:
        row_count = st.number_input(
            "Строк предпросмотра",
            min_value=1,
            max_value=max(1, min(len(df), 500)),
            value=min(20, max(1, len(df))),
            step=1,
            key=f"{key_prefix}_rows",
        )
    with c2:
        max_cols = st.number_input(
            "Столбцов предпросмотра",
            min_value=1,
            max_value=max(1, len(df.columns)),
            value=min(8, len(df.columns)),
            step=1,
            key=f"{key_prefix}_cols",
        )

    all_cols = list(df.columns)
    selected_cols = st.multiselect(
        "Какие именно столбцы показать (необязательно)",
        options=all_cols,
        default=all_cols[:int(max_cols)],
        key=f"{key_prefix}_selected_cols",
    )

    # Если пользователь не выбрал вручную столбцы, показываем первые N.
    cols_to_show = selected_cols if selected_cols else all_cols[:int(max_cols)]
    st.dataframe(
        df.loc[:, cols_to_show].head(int(row_count)),
        use_container_width=True,
        height=360,
    )


# ---------- Загрузка ----------

st.header("1. Загрузите два файла")
left, right = st.columns(2)

with left:
    main_file = st.file_uploader(
        "Основная таблица",
        type=["xlsx", "xlsm", "csv"],
        key="main_file",
        help="Это таблица, в которую будут добавлены найденные данные.",
    )

with right:
    ref_file = st.file_uploader(
        "Справочник",
        type=["xlsx", "xlsm", "csv"],
        key="ref_file",
        help="Из этого файла будут подтягиваться выбранные столбцы.",
    )

if not main_file or not ref_file:
    st.info("Загрузите основную таблицу и справочник, чтобы продолжить.")
    st.stop()

main_bytes = main_file.getvalue()
ref_bytes = ref_file.getvalue()

# Предупреждение по размеру
total_mb = (len(main_bytes) + len(ref_bytes)) / (1024 * 1024)
st.info(f"Общий размер загруженных файлов: {total_mb:.1f} МБ")

if total_mb > 500:
    st.warning(
        "Загружено более 500 МБ. Для обработки такого объёма "
        "желательно запускать приложение на компьютере/сервере с достаточным ОЗУ."
    )

# ---------- Выбор листов и чтение ----------

st.header("2. Выберите листы")
try:
    main_sheets = get_sheet_names(main_bytes, main_file.name)
    ref_sheets = get_sheet_names(ref_bytes, ref_file.name)

    a, b = st.columns(2)
    with a:
        main_sheet = st.selectbox("Лист основной таблицы", main_sheets, key="main_sheet")
    with b:
        ref_sheet = st.selectbox("Лист справочника", ref_sheets, key="ref_sheet")

    with st.spinner("Читаю файлы. Большие Excel-файлы могут загружаться некоторое время..."):
        df_main = load_table(main_bytes, main_file.name, main_sheet).copy()
        df_ref = load_table(ref_bytes, ref_file.name, ref_sheet).copy()

except Exception as exc:
    st.error(f"Не удалось прочитать файл: {exc}")
    st.stop()

if df_main.empty or df_ref.empty:
    st.error("Один из файлов пустой.")
    st.stop()

df_main.columns = unique_column_names(df_main.columns)
df_ref.columns = unique_column_names(df_ref.columns)

# ---------- Предпросмотр ----------

st.header("3. Предпросмотр")
tab_main, tab_ref = st.tabs(["Основная таблица", "Справочник"])

with tab_main:
    preview_table(df_main, "Основная таблица", "main_preview")
with tab_ref:
    preview_table(df_ref, "Справочник", "ref_preview")

# ---------- Настройка сопоставления ----------

st.header("4. Настройте сопоставление")
c1, c2 = st.columns(2)

with c1:
    main_key = st.selectbox(
        "Ключевой столбец в основной таблице",
        list(df_main.columns),
        key="main_key",
    )
with c2:
    ref_key = st.selectbox(
        "Ключевой столбец в справочнике",
        list(df_ref.columns),
        key="ref_key",
    )

available_result_cols = [c for c in df_ref.columns if c != ref_key]
result_cols = st.multiselect(
    "Какие столбцы добавить из справочника?",
    options=available_result_cols,
    default=available_result_cols[:1],
)

c1, c2, c3 = st.columns(3)
with c1:
    ignore_case = st.checkbox("Не учитывать регистр букв", value=True)
with c2:
    trim_spaces = st.checkbox("Убирать пробелы по краям", value=True)
with c3:
    duplicate_rule = st.selectbox(
        "Если ключ повторяется в справочнике",
        ["Первое совпадение", "Последнее совпадение", "Остановить обработку"],
    )

st.caption(
    "Предпросмотр ограничивает только отображение. Сопоставление выполняется "
    "по всем прочитанным строкам файлов."
)

# ---------- Выполнение ----------

st.header("5. Выполните сопоставление")

if st.button("🚀 Выполнить ВПР", type="primary", use_container_width=True):
    if not result_cols:
        st.error("Выберите хотя бы один столбец, который нужно подтянуть.")
        st.stop()

    progress = st.progress(0, text="Подготавливаю данные...")
    try:
        main_work = df_main.copy()
        ref_work = df_ref[[ref_key] + result_cols].copy()

        progress.progress(20, text="Нормализую ключи...")
        main_work["__join_key__"] = main_work[main_key].map(
            lambda x: make_key(x, ignore_case, trim_spaces)
        )
        ref_work["__join_key__"] = ref_work[ref_key].map(
            lambda x: make_key(x, ignore_case, trim_spaces)
        )

        ref_work = ref_work.dropna(subset=["__join_key__"])
        duplicate_mask = ref_work["__join_key__"].duplicated(keep=False)
        duplicate_rows = int(duplicate_mask.sum())
        duplicate_keys = int(ref_work.loc[duplicate_mask, "__join_key__"].nunique())

        if duplicate_rows and duplicate_rule == "Остановить обработку":
            progress.empty()
            st.error(
                f"Найдены повторяющиеся ключи: {duplicate_keys} уникальных ключей "
                f"затрагивают {duplicate_rows} строк. Обработка остановлена."
            )
            st.stop()

        progress.progress(45, text="Обрабатываю дубликаты справочника...")
        keep = "last" if duplicate_rule == "Последнее совпадение" else "first"
        ref_work = ref_work.drop_duplicates(subset=["__join_key__"], keep=keep)

        # Не перезаписываем существующие столбцы основной таблицы.
        rename_map = {}
        for col in result_cols:
            new_name = col if col not in main_work.columns else f"{col}_из_справочника"
            counter = 2
            base_name = new_name
            while new_name in main_work.columns or new_name in rename_map.values():
                new_name = f"{base_name}_{counter}"
                counter += 1
            rename_map[col] = new_name

        ref_work = ref_work.rename(columns=rename_map)

        progress.progress(65, text="Выполняю сопоставление...")
        result = main_work.merge(
            ref_work[["__join_key__"] + list(rename_map.values())],
            on="__join_key__",
            how="left",
            indicator=True,
            sort=False,
            validate="many_to_one",
        )

        result["Статус ВПР"] = result["_merge"].map(
            {"both": "Найдено", "left_only": "Не найдено"}
        )
        result.drop(columns=["__join_key__", "_merge"], inplace=True)

        matched = int((result["Статус ВПР"] == "Найдено").sum())
        unmatched = int((result["Статус ВПР"] == "Не найдено").sum())

        stats = {
            "Всего строк": len(result),
            "Найдено": matched,
            "Не найдено": unmatched,
            "Дублирующиеся строки справочника": duplicate_rows,
            "Уникальные повторяющиеся ключи": duplicate_keys,
        }

        st.session_state["vpr_result"] = result
        st.session_state["vpr_stats"] = stats
        progress.progress(100, text="Готово!")
        progress.empty()

    except Exception as exc:
        progress.empty()
        st.exception(exc)

# ---------- Результат и скачивание ----------

if "vpr_result" in st.session_state:
    result = st.session_state["vpr_result"]
    stats = st.session_state["vpr_stats"]

    st.header("6. Результат")
    m1, m2, m3 = st.columns(3)
    m1.metric("Всего строк", f"{stats['Всего строк']:,}")
    m2.metric("Найдено", f"{stats['Найдено']:,}")
    m3.metric("Не найдено", f"{stats['Не найдено']:,}")

    with st.expander("Подробная статистика"):
        st.json(stats)

    result_preview_rows = st.number_input(
        "Строк результата для предпросмотра",
        min_value=1,
        max_value=max(1, min(len(result), 1000)),
        value=min(100, max(1, len(result))),
        step=1,
    )
    st.dataframe(result.head(int(result_preview_rows)), use_container_width=True)

    not_found = result[result["Статус ВПР"] == "Не найдено"]

    # Формируем готовую книгу для скачивания.
    def _build_excel_bytes(data, missing, summary_data):
        output = io.BytesIO()
        summary_df = pd.DataFrame(
            list(summary_data.items()),
            columns=["Показатель", "Значение"],
        )
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            data.to_excel(writer, sheet_name="Результат", index=False)
            missing.to_excel(writer, sheet_name="Не найдено", index=False)
            summary_df.to_excel(writer, sheet_name="Статистика", index=False)
        return output.getvalue()

    st.download_button(
        "📥 Скачать результат в Excel",
        data=_build_excel_bytes(result, not_found, stats),
        file_name="Результат_Умный_ВПР.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    with st.expander("Посмотреть строки, которые не удалось найти"):
        st.dataframe(not_found.head(1000), use_container_width=True)

st.divider()
st.caption(
    "Важно: приложение обрабатывает файлы в памяти сервера. Для банковских данных "
    "запускайте его только в согласованном защищённом контуре."
)
