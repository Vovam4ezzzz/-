import math
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import pandas as pd
import streamlit as st


# ============================================================
# 1. НАСТРОЙКИ ПРИЛОЖЕНИЯ
# ============================================================

st.set_page_config(
    page_title="Калькулятор КПЭ",
    page_icon="📊",
    layout="wide",
)

st.title("📊 Калькулятор баллов по КПЭ")
st.write(
    "Выберите мотивационную роль, укажите фактические показатели "
    "и нажмите кнопку «Рассчитать баллы»."
)


# ============================================================
# 2. ЗАГРУЗКА EXCEL / CSV
# ============================================================

DEFAULT_FILE = Path(__file__).with_name("MP_КПЭ.xlsx")

uploaded_file = st.file_uploader(
    "Загрузите файл с данными КПЭ (Excel или CSV)",
    type=["xlsx", "xls", "csv"],
)

try:
    if uploaded_file is not None:
        file_name = uploaded_file.name.lower()
        if file_name.endswith(".csv"):
            # Сначала пробуем стандартную кодировку, затем Windows-1251.
            try:
                df = pd.read_csv(uploaded_file, sep=None, engine="python")
            except UnicodeDecodeError:
                uploaded_file.seek(0)
                df = pd.read_csv(
                    uploaded_file, sep=None, engine="python", encoding="cp1251"
                )
        else:
            df = pd.read_excel(uploaded_file)
    elif DEFAULT_FILE.exists():
        df = pd.read_excel(DEFAULT_FILE)
        st.info(f"Используется файл из папки приложения: {DEFAULT_FILE.name}")
    else:
        st.info(
            "Для начала работы загрузите файл MP_КПЭ.xlsx "
            "или другой Excel/CSV-файл с таблицей КПЭ."
        )
        st.stop()
except Exception as exc:
    st.error(f"Не удалось загрузить файл: {exc}")
    st.stop()


# ============================================================
# 3. ПРОВЕРКА И НОРМАЛИЗАЦИЯ СТОЛБЦОВ
# ============================================================

def normalize(text):
    """Нормализация названий столбцов для поиска вариантов написания."""
    return (
        " ".join(str(text).strip().lower().replace("ё", "е").split())
        .replace(" ", "")
        .replace("_", "")
    )


aliases = {
    "Название группы": [
        "Название группы",
        "Наименование группы",
    ],
    "№ Группы": [
        "№ Группы",
        "N группы",
        "Номер группы",
        "Код группы",
    ],
    "Код КПЭ в SAP": [
        "Код КПЭ в SAP",
        "Код КПЭ в SAP КПЭ",
        "Код КПЭ",
        "Код KPI",
    ],
    "КПЭ": [
        "КПЭ",
        "Название КПЭ",
        "Наименование КПЭ",
    ],
    "Баллы": [
        "Баллы",
        "Балл",
    ],
    "Единица": [
        "Единица",
        "Единица измерения",
    ],
}

df.columns = df.columns.astype(str).str.strip()

column_map = {}
normalized_columns = {normalize(col): col for col in df.columns}

for standard_name, variants in aliases.items():
    found = None
    for variant in variants:
        key = normalize(variant)
        if key in normalized_columns:
            found = normalized_columns[key]
            break

    if found is None:
        st.error(
            f"В Excel отсутствует необходимый столбец: «{standard_name}»."
        )
        st.write("Столбцы, найденные в файле:", list(df.columns))
        st.stop()

    column_map[standard_name] = found

df = df.rename(
    columns={
        original_name: standard_name
        for standard_name, original_name in column_map.items()
    }
)

required_columns = list(aliases.keys())
df = df[required_columns].copy()

# Убираем строки без обязательных идентификаторов.
df = df.dropna(
    subset=["Название группы", "№ Группы", "Код КПЭ в SAP", "КПЭ"]
).copy()


def to_number(value):
    """Преобразует числа, в том числе форматированные по-русски строки."""
    if pd.isna(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip().replace("\u00a0", "").replace(" ", "")
    if text in ("", "-", "—"):
        return None

    # В русской записи запятая обычно является десятичным разделителем.
    if "," in text:
        text = text.replace(".", "").replace(",", ".")

    try:
        return float(text)
    except ValueError:
        return None


for col in ["Баллы", "Единица"]:
    df[col] = df[col].apply(to_number)

if df[["Баллы", "Единица"]].isna().any().any():
    st.error(
        "В столбцах «Баллы» или «Единица» есть пустые "
        "или некорректные значения."
    )
    st.stop()

if (df["Единица"] <= 0).any():
    st.error("Значение в столбце «Единица» должно быть больше нуля.")
    st.stop()

if df.empty:
    st.error("В файле нет строк с заполненными данными КПЭ.")
    st.stop()


# ============================================================
# 4. ВЫБОР МОТИВАЦИОННОЙ РОЛИ И КОДА ГРУППЫ
# ============================================================

st.subheader("1. Выбор мотивационной роли")

roles = sorted(df["Название группы"].astype(str).unique().tolist())

selected_role = st.selectbox(
    "Мотивационная роль (название группы)",
    roles,
    key="selected_role",
)

role_df = df[df["Название группы"].astype(str) == selected_role].copy()

group_codes = sorted(
    role_df["№ Группы"].astype(str).unique().tolist()
)

selected_group = st.selectbox(
    "Код роли (№ группы)",
    group_codes,
    key="selected_group",
)

kpi_df = role_df[
    role_df["№ Группы"].astype(str) == selected_group
].copy().reset_index(drop=True)

if kpi_df.empty:
    st.warning("Для выбранной роли не найдены показатели КПЭ.")
    st.stop()

st.subheader("2. Фактические показатели")
st.caption(
    "Для единицы = 1 используйте кнопки + и −. "
    "Для остальных единиц введите фактическое значение числом. "
    "Факт не может быть меньше нуля."
)


# ============================================================
# 5. ВВОД ФАКТА И РАСЧЁТ БАЛЛОВ
# ============================================================

facts = []
results = []

for row_number, row in kpi_df.iterrows():
    kpi_code = str(row["Код КПЭ в SAP"])
    kpi_name = str(row["КПЭ"])
    points = Decimal(str(row["Баллы"]))
    unit = Decimal(str(row["Единица"]))

    st.markdown(f"**{kpi_code} — {kpi_name}**")
    st.caption(f"Баллы: {row['Баллы']:g} · Единица: {row['Единица']:g}")

    # Уникальный ключ привязан к роли, группе и строке таблицы.
    widget_key = f"fact_{normalize(selected_role)}_{normalize(selected_group)}_{row_number}"

    if unit == Decimal("1"):
        if widget_key not in st.session_state:
            st.session_state[widget_key] = 0

        col_minus, col_value, col_plus = st.columns([1, 2, 1])

        with col_minus:
            st.button(
                "−",
                key=f"{widget_key}_minus",
                on_click=lambda key=widget_key: st.session_state.__setitem__(
                    key, max(0, int(st.session_state.get(key, 0)) - 1)
                ),
                use_container_width=True,
            )

        with col_value:
            fact = st.number_input(
                "Факт",
                min_value=0,
                step=1,
                key=widget_key,
                label_visibility="collapsed",
            )

        with col_plus:
            st.button(
                "+",
                key=f"{widget_key}_plus",
                on_click=lambda key=widget_key: st.session_state.__setitem__(
                    key, int(st.session_state.get(key, 0)) + 1
                ),
                use_container_width=True,
            )
    else:
        if widget_key not in st.session_state:
            st.session_state[widget_key] = 0.0

        fact = st.number_input(
            "Факт",
            min_value=0.0,
            step=1.0,
            format="%.2f",
            key=widget_key,
        )

    facts.append(Decimal(str(fact)))

    # Формула из задания:
    # Сумма баллов = Округл(Факт // Единица * Баллы, 2)
    whole_units = (Decimal(str(fact)) // unit)
    score = (whole_units * points).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP
    )

    results.append(
        {
            "Код КПЭ в SAP": kpi_code,
            "КПЭ": kpi_name,
            "Факт": float(fact),
            "Единица": float(unit),
            "Баллы за единицу": float(points),
            "Сумма баллов": float(score),
        }
    )

    st.divider()


# ============================================================
# 6. КНОПКА РАСЧЁТА И ИТОГОВАЯ ТАБЛИЦА
# ============================================================

if st.button("Рассчитать баллы", type="primary", use_container_width=True):
    result_df = pd.DataFrame(results)
    total_score = sum(
        (Decimal(str(item["Сумма баллов"])) for item in results),
        Decimal("0.00"),
    ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    st.session_state["calculated_result"] = result_df
    st.session_state["calculated_total"] = total_score
    st.session_state["calculated_role"] = selected_role
    st.session_state["calculated_group"] = selected_group

if "calculated_result" in st.session_state:
    if (
        st.session_state.get("calculated_role") == selected_role
        and st.session_state.get("calculated_group") == selected_group
    ):
        st.subheader("3. Результат расчёта")

        st.dataframe(
            st.session_state["calculated_result"],
            use_container_width=True,
            hide_index=True,
        )

        st.metric(
            "Итого баллов",
            f"{st.session_state['calculated_total']:.2f}",
        )

        csv_data = st.session_state["calculated_result"].to_csv(
            index=False, sep=";", decimal=","
        ).encode("utf-8-sig")

        st.download_button(
            "Скачать результат в CSV",
            data=csv_data,
            file_name="Расчет_баллов_КПЭ.csv",
            mime="text/csv",
            use_container_width=True,
        )
