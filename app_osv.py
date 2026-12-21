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
        end_kt_76va = float(r_76_va["
