import io
import re
import hmac
import pandas as pd
import streamlit as st


# ---------------- ЗАЩИТА ПАРОЛЕМ ----------------

def check_password() -> bool:
    def password_entered():
        if hmac.compare_digest(st.session_state["password"], st.secrets["app_password"]):
            st.session_state["password_correct"] = True
            del st.session_state["password"]
        else:
            st.session_state["password_correct"] = False

    if st.session_state.get("password_correct", False):
        return True

    st.title("Экспресс-аудит ОСВ из 1С")
    st.text_input(
        "Введите пароль для входа",
        type="password",
        on_change=password_entered,
        key="password",
    )
    if "password_correct" in st.session_state and not st.session_state["password_correct"]:
        st.error("Неверный пароль.")
    return False


# ---------------- ПАРСИНГ ОСВ И АКТА СВЕРКИ ----------------

def parse_1c_osv(uploaded_file) -> pd.DataFrame:
    raw = pd.read_excel(uploaded_file, header=None, dtype=str)

    header_row = None
    for idx, row in raw.iterrows():
        row_text = " ".join(str(x) for x in row.dropna())
        if re.search(r"(Счет|Субконто)", row_text, re.IGNORECASE):
            header_row = idx
            break

    if header_row is None:
        raise ValueError("Не удалось найти строку заголовка ('Счет' или 'Субконто') в файле ОСВ.")

    uploaded_file.seek(0)
    df = pd.read_excel(uploaded_file, skiprows=header_row + 2, header=None)

    if df.shape[1] < 7:
        raise ValueError(f"Ожидалось минимум 7 колонок, найдено: {df.shape[1]}")

    df = df.iloc[:, :7].copy()
    df.columns = [
        "name",
        "start_dt", "start_kt",
        "turn_dt", "turn_kt",
        "end_dt", "end_kt",
    ]

    df["name"] = df["name"].fillna("").astype(str).str.strip()
    df = df[df["name"].ne("") & df["name"].ne("nan")]
    df = df[~df["name"].str.match(r"^Итого$", case=False, na=False)]

    num_cols = ["start_dt", "start_kt", "turn_dt", "turn_kt", "end_dt", "end_kt"]
    for col in num_cols:
        df[col] = (
            df[col]
            .fillna(0)
            .astype(str)
            .str.replace("\xa0", "", regex=False)
            .str.replace(" ", "", regex=False)
            .str.replace(",", ".", regex=False)
        )
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    account_pattern = re.compile(r"^(\d{2}(?:\.[0-9А-Яа-яA-Za-z]{1,3})?)(?:\s|$)")
    contract_hint_pattern = re.compile(
        r"(без договора|<.*>|основной договор|договор\b|№|от\s+\d{2}\.\d{2}\.\d{2,4}|счет\b|не указан|пуст)",
        re.IGNORECASE,
    )

    current_acc = ""
    current_counterparty = ""
    acc_list = []
    cp_list = []

    for val in df["name"]:
        text = str(val)
        acc_match = account_pattern.match(text)
        if acc_match:
            current_acc = acc_match.group(1).upper()
            current_counterparty = ""
        elif not contract_hint_pattern.search(text):
            current_counterparty = text

        acc_list.append(current_acc)
        cp_list.append(current_counterparty)

    df["account"] = acc_list
    df["counterparty"] = cp_list
    return df.reset_index(drop=True)


def parse_reconciliation_act_saldo(uploaded_file) -> tuple[float, float]:
    """
    Ищет строку 'Сальдо конечное' / 'Конечное сальдо' / 'Итого по акту' в Акте сверки (Excel)
    и возвращает (конечное_Дт, конечное_Кт).
    """
    uploaded_file.seek(0)
    raw = pd.read_excel(uploaded_file, header=None, dtype=str)
    dt_val, kt_val = 0.0, 0.0

    for _, row in raw.iterrows():
        row_text = " ".join(str(x) for x in row.dropna()).lower()
        if re.search(r"(сальдо конечн|конечное сальдо|итого по акту)", row_text):
            nums = []
            for cell in row.dropna():
                s = (
                    str(cell)
                    .replace("\xa0", "")
                    .replace(" ", "")
                    .replace(",", ".")
                )
                if re.fullmatch(r"\d+(?:\.\d{1,2})?", s):
                    nums.append(float(s))
            if len(nums) >= 2:
                dt_val, kt_val = nums[0], nums[1]
            elif len(nums) == 1:
                dt_val = nums[0]
            break

    return dt_val, kt_val


def _format_russian_columns(df: pd.DataFrame) -> pd.DataFrame:
    rename_map = {
        "account": "Счет",
        "counterparty": "Контрагент",
        "name": "Договор / Субконто",
        "start_dt": "Нач. сальдо Дт",
        "start_kt": "Нач. сальдо Кт",
        "turn_dt": "Оборот Дт",
        "turn_kt": "Оборот Кт",
        "end_dt": "Кон. сальдо Дт",
        "end_kt": "Кон. сальдо Кт",
    }
    cols_order = [
        "account", "counterparty", "name",
        "start_dt", "start_kt", "turn_dt", "turn_kt", "end_dt", "end_kt",
    ]
    extra_cols = [c for c in df.columns if c not in cols_order]
    final_cols = [c for c in cols_order if c in df.columns] + extra_cols
    return df[final_cols].rename(columns=rename_map)


# ---------------- ПРОВЕРКИ ----------------

def _get_account_row(df: pd.DataFrame, acc_code: str):
    pattern = rf"^{re.escape(acc_code.upper())}(?:\s|$)"
    matched = df[df["name"].fillna("").astype(str).str.upper().str.match(pattern, na=False)]
    return matched.iloc[0] if not matched.empty else None


def _evaluate_vat_pair(
    check_name: str,
    base_label: str,
    base_val: float,
    vat_label: str,
    vat_val: float,
    tolerance: float = 1.0,
) -> list[dict]:
    rates = [
        ("22% (22/122)", 22 / 122),
        ("20% (20/120)", 20 / 120),
        ("10% (10/110)", 10 / 110),
        ("7% (7/107)", 7 / 107),
        ("5% (5/105)", 5 / 105),
    ]

    exact_matches = []
    for label, factor in rates:
        expected = round(base_val * factor, 2)
        if abs(vat_val - expected) <= tolerance:
            exact_matches.append(label)

    min_vat = round(base_val * (5 / 105), 2)
    max_vat = round(base_val * (22 / 122), 2)

    if base_val == 0 and vat_val == 0:
        status = "ОК (движений/остатков нет)"
        deviation = 0.0
        expected_str = "0.00"
    elif exact_matches:
        matched_label = exact_matches[0]
        factor = dict(rates)[matched_label]
        expected_val = round(base_val * factor, 2)
        deviation = round(vat_val - expected_val, 2)
        status = f"ОК (сходится по ставке {matched_label})"
        expected_str = f"{expected_val:.2f}"
    elif min_vat - tolerance <= vat_val <= max_vat + tolerance:
        deviation = "-"
        status = "ПРОВЕРИТЬ (в диапазоне 5%–22%: смешанные ставки или частичный вычет)"
        expected_str = f"{min_vat:.2f} – {max_vat:.2f}"
    else:
        deviation = "-"
        if vat_val < min_vat:
            status = f"ОШИБКА: {vat_label} МЕНЬШЕ минимума"
        else:
            status = f"ОШИБКА: {vat_label} БОЛЬШЕ максимума (возможен не восстановлен НДС)"
        expected_str = f"{min_vat:.2f} – {max_vat:.2f}"

    return [{
        "Проверка": check_name,
        "База (счет)": base_label,
        "Сумма базы": round(base_val, 2),
        "НДС (счет)": vat_label,
        "Ожидаемый НДС": expected_str,
        "Факт НДС": round(vat_val, 2),
        "Отклонение": deviation,
        "Статус": status,
    }]


def check_vat_all_advances(df: pd.DataFrame, tolerance: float = 1.0) -> pd.DataFrame:
    r_62_02 = _get_account_row(df, "62.02")
    r_76_av = _get_account_row(df, "76.АВ")
    r_60_02 = _get_account_row(df, "60.02")
    r_76_va = _get_account_row(df, "76.ВА")

    rows = []

    if r_62_02 is not None or r_76_av is not None:
        end_kt_62 = float(r_62_02["end_kt"]) if r_62_02 is not None else 0.0
        end_dt_76av = float(r_76_av["end_dt"]) if r_76_av is not None else 0.0
        turn_kt_62 = float(r_62_02["turn_kt"]) if r_62_02 is not None else 0.0
        turn_dt_76av = float(r_76_av["turn_dt"]) if r_76_av is not None else 0.0
        turn_dt_62 = float(r_62_02["turn_dt"]) if r_62_02 is not None else 0.0
        turn_kt_76av = float(r_76_av["turn_kt"]) if r_76_av is not None else 0.0

        rows.extend(_evaluate_vat_pair(
            "1. Полученные авансы: конечное сальдо",
            "Кт 62.02 (кон)", end_kt_62, "Дт 76.АВ (кон)", end_dt_76av, tolerance,
        ))
        rows.extend(_evaluate_vat_pair(
            "2. Полученные авансы: начисление НДС (оборот)",
            "Оборот Кт 62.02", turn_kt_62, "Оборот Дт 76.АВ", turn_dt_76av, tolerance,
        ))
        rows.extend(_evaluate_vat_pair(
            "3. Полученные авансы: вычет НДС (оборот)",
            "Оборот Дт 62.02", turn_dt_62, "Оборот Кт 76.АВ", turn_kt_76av, tolerance,
        ))
    else:
        rows.append({
            "Проверка": "Блок 1: 62.02 vs 76.АВ",
            "База (счет)": "-", "Сумма базы": 0.0,
            "НДС (счет)": "-", "Ожидаемый НДС": "0.00",
            "Факт НДС": 0.0, "Отклонение": 0.0,
            "Статус": "Счета 62.02 и 76.АВ отсутствуют в выгрузке",
        })

    if r_60_02 is not None or r_76_va is not None:
        end_dt_60 = float(r_60_02["end_dt"]) if r_60_02 is not None else 0.0
        end_kt_76va = float(r_76_va["end_kt"]) if r_76_va is not None else 0.0
        turn_dt_60 = float(r_60_02["turn_dt"]) if r_60_02 is not None else 0.0
        turn_kt_76va = float(r_76_va["turn_kt"]) if r_76_va is not None else 0.0
        turn_kt_60 = float(r_60_02["turn_kt"]) if r_60_02 is not None else 0.0
        turn_dt_76va = float(r_76_va["turn_dt"]) if r_76_va is not None else 0.0

        rows.extend(_evaluate_vat_pair(
            "4. Выданные авансы: конечное сальдо",
            "Дт 60.02 (кон)", end_dt_60, "Кт 76.ВА (кон)", end_kt_76va, tolerance,
        ))
        rows.extend(_evaluate_vat_pair(
            "5. Выданные авансы: вычет НДС (оборот)",
            "Оборот Дт 60.02", turn_dt_60, "Оборот Кт 76.ВА", turn_kt_76va, tolerance,
        ))
        rows.extend(_evaluate_vat_pair(
            "6. Выданные авансы: восстановление НДС (оборот)",
            "Оборот Кт 60.02", turn_kt_60, "Оборот Дт 76.ВА", turn_dt_76va, tolerance,
        ))
    else:
        rows.append({
            "Проверка": "Блок 2: 60.02 vs 76.ВА",
            "База (счет)": "-", "Сумма базы": 0.0,
            "НДС (счет)": "-", "Ожидаемый НДС": "0.00",
            "Факт НДС": 0.0, "Отклонение": 0.0,
            "Статус": "Счета 60.02 и 76.ВА отсутствуют в выгрузке",
        })

    return pd.DataFrame(rows)


def audit_osv(df: pd.DataFrame, tolerance: float = 1.0, only_nonzero_end: bool = True) -> dict[str, pd.DataFrame]:
    results = {}

    # 1. Красное сальдо
    red_balance = df[(df["end_dt"] < -0.01) | (df["end_kt"] < -0.01)].copy()
    red_balance["Комментарий"] = "Красное (отрицательное) конечное сальдо"
    results["Красное_сальдо"] = _format_russian_columns(red_balance)

    # 2. Незачтенные авансы на 60 / 62
    acc_60_62 = df[df["account"].fillna("").astype(str).str.startswith(("60", "62"))].copy()
    unsettled = acc_60_62[(acc_60_62["end_dt"] > 0.01) & (acc_60_62["end_kt"] > 0.01)].copy()
    unsettled["Мин. сумма к зачету"] = unsettled[["end_dt", "end_kt"]].min(axis=1)
    unsettled["Комментарий"] = "Одновременно Дт и Кт (вероятно, не зачтен аванс)"
    results["Незачтенные_авансы_60_62"] = _format_russian_columns(unsettled)

    # 3. Пустая аналитика
    empty_pattern = re.compile(r"(<.*>|пуст|не указан|без договора)", re.IGNORECASE)
    empty_analytics = df[
        df["name"].fillna("").astype(str).apply(lambda x: bool(empty_pattern.search(str(x))))
    ].copy()
    if only_nonzero_end:
        empty_analytics = empty_analytics[
            (empty_analytics["end_dt"].abs() > 0.01) | (empty_analytics["end_kt"].abs() > 0.01)
        ]
    empty_analytics["Комментарий"] = "Пустое или незаполненное субконто"
    results["Пустая_аналитика"] = _format_russian_columns(empty_analytics)

    # 4. Сверка НДС с авансов
    results["НДС_авансы_сальдо_и_обороты"] = check_vat_all_advances(df, tolerance=tolerance)
    return results


def build_excel_bytes(results: dict[str, pd.DataFrame]) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        summary_rows = []
        for sheet_name, data in results.items():
            summary_rows.append({"Проверка": sheet_name, "Найдено записей": len(data)})
            if not data.empty:
                data.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Сводка", index=False)
    return buffer.getvalue()


# ---------------- ВЕБ-ИНТЕРФЕЙС STREAMLIT ----------------

st.set_page_config(page_title="Экспресс-аудит ОСВ (1С)", layout="wide")

if not check_password():
    st.stop()

st.title("Экспресс-аудит ОСВ из 1С")
st.caption("Проверка красного сальдо, незачтенных авансов (60/62), пустой аналитики, НДС с авансов и сверка Акта сверки с 76.АВ / 76.ВА.")

with st.sidebar:
    st.header("Настройки")
    tolerance = st.number_input(
        "Допуск на округление НДС (₽)",
        min_value=0.0,
        max_value=100.0,
        value=1.0,
        step=0.5,
    )
    only_nonzero_end = st.checkbox(
        "Скрывать нулевые конечные остатки в «Пустой аналитике»",
        value=True,
    )
    st.markdown(
        "**Как выгрузить ОСВ из 1С:**\n"
        "- Для проверки НДС с авансов: общая *ОСВ* с галочкой **По субсчетам**.\n"
        "- Для проверки авансов 60/62: *ОСВ по счету 60/62* с развернутым сальдо по договорам."
    )
    if st.button("Выйти"):
        st.session_state["password_correct"] = False
        st.rerun()

tab_main, tab_act = st.tabs([
    "1. Аудит ОСВ",
    "2. Акт сверки vs 76.АВ / 76.ВА",
])

with tab_main:
    uploaded_file = st.file_uploader("Загрузите выгрузку ОСВ в формате Excel (.xlsx)", type=["xlsx"], key="osv_main")

    if uploaded_file is not None:
        try:
            with st.spinner("Анализируем файл..."):
                df = parse_1c_osv(uploaded_file)
                findings = audit_osv(df, tolerance=tolerance, only_nonzero_end=only_nonzero_end)
                excel_bytes = build_excel_bytes(findings)

            vat_df = findings["НДС_авансы_сальдо_и_обороты"]
            vat_issues = vat_df["Статус"].str.contains("ОШИБКА|ПРОВЕРИТЬ", case=False, na=False).sum()

            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Красное сальдо", len(findings["Красное_сальдо"]))
            col2.metric("Незачтенные авансы (60/62)", len(findings["Незачтенные_авансы_60_62"]))
            col3.metric("Пустая аналитика", len(findings["Пустая_аналитика"]))
            col4.metric("Замечания по НДС (авансы)", int(vat_issues))

            st.download_button(
                label="Скачать полный отчет (Excel)",
                data=excel_bytes,
                file_name="audit_report.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

            sub1, sub2, sub3, sub4 = st.tabs([
                "НДС с авансов (62.02 / 60.02)",
                "Красное сальдо",
                "Незачтенные авансы (60/62)",
                "Пустая аналитика",
            ])

            with sub1:
                st.dataframe(vat_df, use_container_width=True, hide_index=True)
            with sub2:
                if findings["Красное_сальдо"].empty:
                    st.success("Отрицательных конечных остатков не найдено.")
                else:
                    st.dataframe(findings["Красное_сальдо"], use_container_width=True, hide_index=True)
            with sub3:
                if findings["Незачтенные_авансы_60_62"].empty:
                    st.success("Развернутого сальдо по одному контрагенту/договору не найдено.")
                else:
                    st.dataframe(findings["Незачтенные_авансы_60_62"], use_container_width=True, hide_index=True)
            with sub4:
                if findings["Пустая_аналитика"].empty:
                    st.success("Пустых или незаполненных субконто с остатком на конец периода не найдено.")
                else:
                    st.dataframe(findings["Пустая_аналитика"], use_container_width=True, hide_index=True)

        except Exception as e:
            st.error(f"Ошибка при обработке файла: {e}")

with tab_act:
    st.subheader("Сверка: Акт сверки vs ОСВ 76.АВ / 76.ВА")
    st.caption("Для контрагентов с фиксированной ставкой НДС: сравнивает конечный аванс по Акту сверки с остатком на 76.АВ или 76.ВА.")

    c1, c2 = st.columns(2)
    acc_type = c1.selectbox("Счет для проверки", ["76.АВ (полученные авансы)", "76.ВА (выданные авансы)"])
    vat_label = c2.selectbox("Фиксированная ставка НДС", ["22%", "20%", "10%", "7%", "5%"])
    rate_map = {
        "22%": 22 / 122,
        "20%": 20 / 120,
        "10%": 10 / 110,
        "7%": 7 / 107,
        "5%": 5 / 105,
    }

    act_file = st.file_uploader("Загрузите Акт сверки (.xlsx)", type=["xlsx"], key="act_file")
    osv76_file = st.file_uploader("Загрузите ОСВ по 76.АВ или 76.ВА (.xlsx)", type=["xlsx"], key="osv76_file")

    if act_file and osv76_file:
        try:
            act_dt, act_kt = parse_reconciliation_act_saldo(act_file)
            df_76 = parse_1c_osv(osv76_file)

            is_av = acc_type.startswith("76.АВ")
            advance_sum = act_kt if is_av else act_dt
            row_76 = _get_account_row(df_76, "76.АВ" if is_av else "76.ВА")
            fact_vat = (float(row_76["end_dt"]) if is_av else float(row_76["end_kt"])) if row_76 is not None else 0.0

            expected_vat = round(advance_sum * rate_map[vat_label], 2)
            diff = round(fact_vat - expected_vat, 2)

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Аванс по Акту сверки", f"{advance_sum:,.2f} ₽")
            m2.metric(f"Расчётный НДС ({vat_label})", f"{expected_vat:,.2f} ₽")
            m3.metric("Факт по ОСВ", f"{fact_vat:,.2f} ₽")
            m4.metric("Отклонение", f"{diff:,.2f} ₽")

            if abs(diff) <= tolerance:
                st.success("Всё сходится: НДС с авансов отражён верно.")
            elif diff > 0:
                st.warning(
                    "Факт БОЛЬШЕ расчёта — вероятнее всего, по закрытым авансам "
                    + ("не принят к вычету НДС (76.АВ)." if is_av else "не восстановлен НДС (76.ВА).")
                )
            else:
                st.error(
                    "Факт МЕНЬШЕ расчёта — по авансу "
                    + ("не начислен НДС (не выписан авансовый с/ф на 76.АВ)." if is_av else "не принят к вычету НДС на 76.ВА.")
                )
        except Exception as e:
            st.error(f"Ошибка при сверке: {e}")
