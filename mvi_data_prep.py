import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
import pandas as pd
from openpyxl.utils import get_column_letter

# ==============================================================================
# CONFIGURAZIONE PERCORSI (relativi)
# ==============================================================================
INPUT_DIR = Path(r"..\02-TEST\406\406")
OUTPUT_DIR = Path(r"..\02-TEST\OUT")

# ==============================================================================
# TRACCIATO FISSO DI OUTPUT (ordine e nomi esatti delle 70 colonne)
# ==============================================================================
OUTPUT_COLUMNS = [
    "SOURCE",
    "ESITO",
    "CMCID",
    "DESCRIPTION",
    "Transaction type",
    "Transaction date",
    "DE2   Account number",
    "DE4   Transaction amount",
    "DE5   Settlement amount",
    "DE6   Cardholder billing amount",
    "DE26  Card Acceptor Business Code (MCC)",
    "DE49  Transaction currency code",
    "DE50  Reconciliation currency code",
    "DE51  Cardholder billing currency code",
    "DE43 S6 Country code",
    "DE9   Settlement conversion rate",
    "DE10  Cardholder billing conversion rate",
    "DE14  Date Expiration",
    "DE 22—POS Entry Mode",
    "DE25  Message Reason Code",
    "DE32 Acquiring Institution ID Code",
    "DE33 Forwarding Institution ID Code",
    "DE38  Approval code",
    "DE42 Card Acceptor ID Code",
    "DE43  Card acceptor name and location",
    "DE63  Transaction life cycle ID",
    "DE93  Transaction destination institution ID code",
    "DE94  Transaction originator institution ID code",
    "DE100  receiving institution identification code",
    "DE48  Additional data PDS0043",
    "DE48  Additional data PDS0045",
    "DE48  Additional data PDS0670 S1 (Payer Name pos 1-25)",
    "DE48  Additional data PDS0670 S2 (Payer Address pos 26-55)",
    "DE48  Additional data PDS0670 S3 (Payer City pos 56-80)",
    "DE48  Additional data PDS0670 S4 (Payer State pos 81-83)",
    "DE48  Additional data PDS0670 S5 (Payer Country Code pos 84-86)",
    "DE48  Additional data PDS0670 S6 (Payer Postal Code pos 87-96)",
    "DE48  Additional data PDS0670 S7 (Payer Date of Birth pos 97-104)",
    "DE71  message number",
    "DE48  Additional data PDS0501",
    "DE48  Additional data PDS0505",
    "DE48  Additional data PDS0506",
    "DE48  Additional data PDS0507",
    "DE48  Additional data PDS0511",
    "DE48  Additional data PDS0596 S1",
    "DE48  Additional data PDS0596 S2",
    "DE48  Additional data PDS0715 S1",
    "DE48  Additional data PDS0715 S2",
    "DE48  Additional data PDS0715 S3",
    "DE48  Additional data PDS0715 S4",
    "DE48  Additional data PDS0715 S5",
    "DE48  Additional data PDS0715 S6",
    "DE48  Additional data PDS0715 S7",
    "DE48  Additional data PDS0715 S8",
    "DE48  Additional data PDS0715 S9",
    "DE48  Additional data PDS0715 S10",
    "DE48  Additional data PDS0715 S11",
    "DE48  Additional data PDS0715 S12",
    "DE48 Account Number PDS0001",
    "DE48 Reversal PDS0025",
    "DE48 Cash Advances PDS0706",
    "DE48 Token Assurance Level PDS0058",
    "DE48 Token Requestor ID PDS0059",
    "DE48 Wallet Identifier PDS0207",
    "DE48 Device Type PDS0198",
    "DE48 Terminal Type PDS0023",
    "DE48 ECB foreign exchange PDS0142",
    "DE48 Categori Code/Sub category PDS0218",
    "DE54 Amounts, Additional",
    "DE48 Clearing Currency Conversion Identifier PDS0015",
]

# Elenco colonne di input coinvolte nelle regole dello Step 2
STEP2_INPUT_COLS = [
    "EVIDENZE", "ERRORI", "CMCID", "CMC ID", "DE2   Account number",
    "Description", "Authorization", "AuthType",
    "DE4", "DE6", "DE18", "DE49", "DE51",
    "ACQCountry", "ACQName", "TestName",
    "DE38", "TRAN ID", "DE7", "DE63",
]

# Pattern case-insensitive con confini non alfabetici (evita falsi positivi es. "POSTE", "DEPOSITO", "clessidra")
ATM_PATTERN = re.compile(r"(?<![a-zA-Z])(?:prelievo|atm)(?![a-zA-Z])", re.IGNORECASE)
POS_OR_PAGAMENTO_PATTERN = re.compile(r"(?<![a-zA-Z])(?:pagamento|pos)(?![a-zA-Z])", re.IGNORECASE)
PURCHASE_PATTERN = re.compile(r"(?<![a-zA-Z])(?:pagamento|pos|click\s+to\s+pay)(?![a-zA-Z])", re.IGNORECASE)
CLICK_TO_PAY_PATTERN = re.compile(r"(?<![a-zA-Z])click\s+to\s+pay(?![a-zA-Z])", re.IGNORECASE)
CHIP_PATTERN = re.compile(r"(?<![a-zA-Z])chip(?![a-zA-Z])", re.IGNORECASE)
BANDA_PATTERN = re.compile(r"(?<![a-zA-Z])banda(?![a-zA-Z])", re.IGNORECASE)
ECOMMERCE_PATTERN = re.compile(r"(?<![a-zA-Z])e-?commerce(?![a-zA-Z])", re.IGNORECASE)
CONTACTLESS_ONLY_PATTERN = re.compile(r"(?<![a-zA-Z])contactless(?![a-zA-Z])", re.IGNORECASE)
CONTACTLESS_PATTERN = re.compile(r"(?<![a-zA-Z])(?:contactless|cless)(?![a-zA-Z])", re.IGNORECASE)
ESTERO_PATTERN = re.compile(r"(?<![a-zA-Z])estero(?![a-zA-Z])", re.IGNORECASE)


# ==============================================================================
# UTILITY DI NORMALIZZAZIONE E TRASFORMAZIONE
# ==============================================================================
def normalize_header(name: str) -> str:
    """Normalizza spazi multipli e tabulazioni per il confronto tra intestazioni."""
    return re.sub(r"\s+", " ", str(name).strip())


def normalize_header_ci(name: str) -> str:
    """Normalizza spazi e converte in minuscolo per il lookup case-insensitive."""
    return normalize_header(name).casefold()


def clean_str(val) -> str:
    """Restituisce una stringa pulita dagli spazi esterni, oppure '' se assente."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return str(val).strip()


def first_non_empty(values: list[str]) -> str:
    """Restituisce il primo valore stringa non vuoto della lista."""
    for v in values:
        if v:
            return v
    return ""


def split_token(val: str, index: int) -> str:
    """Estrae il token in posizione index (0-based) separato da spazi."""
    tokens = val.split()
    return tokens[index] if len(tokens) > index else ""


def strip_leading_zeros(val: str) -> str:
    """
    Elimina eventuali zeri iniziali preservando lo '0' singolo o prima del separatore decimale.
    Esempi: '00001250' -> '1250', '00,50' -> '0,50', '000' -> '0', '-00120' -> '-120'.
    """
    s = clean_str(val)
    if not s:
        return ""

    sign = ""
    if s[0] in {"+", "-"}:
        sign = s[0]
        body = s[1:]
    else:
        body = s

    if not body:
        return s

    stripped = body.lstrip("0")
    if not stripped:
        return "0"
    if stripped[0] in {",", "."}:
        return f"{sign}0{stripped}"
    return f"{sign}{stripped}"


def normalize_amount(val: str) -> str:
    """
    Elimina eventuali zeri iniziali; se è presente un separatore decimale (',' o '.'),
    moltiplica il valore per 100 usando Decimal (evita errori float).
    Gestisce anche eventuali separatori delle migliaia (es. '1.234,56' o '1,234.56').
    """
    s = re.sub(r"\s+", "", clean_str(val))
    if not s:
        return ""

    # Nessuna virgola e nessun punto: elimina solo gli eventuali zeri iniziali
    if "," not in s and "." not in s:
        return strip_leading_zeros(s)

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            # Formato europeo: es. 1.234,56 -> 1234.56
            num_str = s.replace(".", "").replace(",", ".")
        else:
            # Formato US: es. 1,234.56 -> 1234.56
            num_str = s.replace(",", "")
    elif "," in s:
        if s.count(",") > 1:
            # Più virgole senza punto: separatori delle migliaia (es. 1,234,567)
            return strip_leading_zeros(s.replace(",", ""))
        # Singola virgola: separatore decimale (es. 12,50 -> 12.50)
        num_str = s.replace(",", ".")
    else:
        if s.count(".") > 1:
            # Più punti senza virgola: separatori delle migliaia (es. 1.234.567)
            return strip_leading_zeros(s.replace(".", ""))
        # Singolo punto: separatore decimale (es. 12.50)
        num_str = s

    try:
        num = Decimal(num_str) * Decimal("100")
    except InvalidOperation:
        # Se non è un numero valido (es. testo o '-'), preserva il valore senza zeri iniziali
        return strip_leading_zeros(s)

    if num == 0:
        return "0"
    if num == num.to_integral_value():
        return str(int(num))
    return format(num.normalize(), "f")


def classify_from_description(description: str) -> tuple[str, str]:
    """Restituisce (transaction_type, default_mcc) in base alle parole chiave in DESCRIPTION."""
    if not description:
        return "", ""
    if ATM_PATTERN.search(description):
        return "ATM", "6011"
    if PURCHASE_PATTERN.search(description):
        return "Purchase", "5999"
    return "", ""


def derive_pos_entry_mode(description: str) -> str:
    """
    Deriva DE 22—POS Entry Mode da DESCRIPTION.
    Le regole più specifiche ('click to pay', combinazioni con 'estero') vengono valutate per prime.
    Nel caso Purchase + 'estero' viene riconosciuta solo la parola esplicita 'contactless'.
    """
    if not description:
        return ""

    is_click_to_pay = bool(CLICK_TO_PAY_PATTERN.search(description))
    is_atm = bool(ATM_PATTERN.search(description))
    is_purchase = bool(POS_OR_PAGAMENTO_PATTERN.search(description))
    has_chip = bool(CHIP_PATTERN.search(description))
    has_banda = bool(BANDA_PATTERN.search(description))
    has_ecommerce = bool(ECOMMERCE_PATTERN.search(description))
    has_contactless_only = bool(CONTACTLESS_ONLY_PATTERN.search(description))
    has_contactless = bool(CONTACTLESS_PATTERN.search(description))
    has_estero = bool(ESTERO_PATTERN.search(description))

    if is_click_to_pay:
        return "M20201C99001"

    if is_atm:
        if has_chip and has_estero:
            return "M11401C1334C"
        if has_chip:
            return "511901C13346"
        if has_banda:
            return "211901C13346"

    if is_purchase:
        if has_contactless_only and has_estero:
            return "199010M00000"
        if has_contactless:
            return "M10201M99001"
        if has_ecommerce:
            return "199050S00000"
        if has_chip:
            return "M10201C99001"
        if has_banda:
            return "21201C99001"

    return ""


def build_column_mapping(input_cols: list[str], target_cols: list[str]) -> dict[str, str]:
    """
    Step 1: mappa le colonne di input verso i nomi esatti del tracciato di output.
    Esegue prima il match esatto; se assente, tenta il match ignorando spazi doppi/finali.
    """
    exact_targets = set(target_cols)
    norm_targets = {normalize_header(col): col for col in target_cols}

    rename_map = {}
    used_targets = set()

    for col in input_cols:
        col_str = str(col)
        if col_str in exact_targets and col_str not in used_targets:
            rename_map[col] = col_str
            used_targets.add(col_str)
        else:
            norm = normalize_header(col_str)
            if norm in norm_targets and norm_targets[norm] not in used_targets:
                rename_map[col] = norm_targets[norm]
                used_targets.add(norm_targets[norm])

    return rename_map


def build_ci_lookup(df: pd.DataFrame) -> dict[str, str]:
    """Mappa l'intestazione normalizzata minuscola al nome reale della colonna (prima occorrenza)."""
    lookup: dict[str, str] = {}
    for col in df.columns:
        key = normalize_header_ci(str(col))
        if key not in lookup:
            lookup[key] = col
    return lookup


def has_any_input_col(col_lookup: dict[str, str], candidates: list[str]) -> bool:
    return any(normalize_header_ci(c) in col_lookup for c in candidates)


def get_input_value(row_dict: dict, col_lookup: dict[str, str], col_name: str) -> str:
    actual_col = col_lookup.get(normalize_header_ci(col_name))
    if actual_col is None:
        return ""
    return clean_str(row_dict.get(actual_col, ""))


# ==============================================================================
# STEP 2: REGOLE DI TRASFORMAZIONE
# ==============================================================================
def apply_step2_rules(
    df_raw: pd.DataFrame,
    df_aligned: pd.DataFrame,
    col_lookup: dict[str, str],
    file_path: Path,
) -> pd.DataFrame:
    """Applica le regole dello Step 2 al DataFrame già allineato dallo Step 1."""
    result = df_aligned.copy()
    col_pos = {col: idx for idx, col in enumerate(result.columns)}

    # SOURCE: valorizzata con il nome del file Excel di origine
    result["SOURCE"] = file_path.name
    is_clear_file = "clear" in file_path.stem.casefold()

    has_cmcid = has_any_input_col(col_lookup, ["CMCID", "CMC ID", "DE2   Account number"])
    has_desc = has_any_input_col(col_lookup, ["Description", "Authorization", "AuthType"])
    has_de4 = has_any_input_col(col_lookup, ["DE4"])
    has_de6 = has_any_input_col(col_lookup, ["DE6"])
    has_de18 = has_any_input_col(col_lookup, ["DE18"])
    has_de49 = has_any_input_col(col_lookup, ["DE49"])
    has_de51 = has_any_input_col(col_lookup, ["DE51"])
    has_country_src = has_any_input_col(col_lookup, ["ACQCountry", "TestName"])
    has_de38_src = has_any_input_col(col_lookup, ["Evidenze", "DE38"])
    has_de43_src = has_any_input_col(col_lookup, ["ACQName", "TestName"])
    has_de63_src = has_any_input_col(col_lookup, ["TRAN ID", "DE7", "DE63"])

    for row_idx, raw_row in enumerate(df_raw.to_dict(orient="records")):
        # 1) ESITO:
        # Se il nome del file contiene "clear" (case-insensitive) -> "APV".
        # Altrimenti: 2° token di EVIDENZE; se EVIDENZE è vuoto ma ERRORI è valorizzato -> ERRORI;
        # se entrambi mancano o sono vuoti -> "DCL".
        if is_clear_file:
            result.iat[row_idx, col_pos["ESITO"]] = "APV"
        else:
            evidenze_raw = get_input_value(raw_row, col_lookup, "EVIDENZE")
            errori_raw = get_input_value(raw_row, col_lookup, "ERRORI")
            if evidenze_raw:
                result.iat[row_idx, col_pos["ESITO"]] = split_token(evidenze_raw, 1)
            elif errori_raw:
                result.iat[row_idx, col_pos["ESITO"]] = errori_raw
            else:
                result.iat[row_idx, col_pos["ESITO"]] = "DCL"

        # 2) CMCID: primo non vuoto tra CMCID, CMC ID, DE2   Account number
        if has_cmcid:
            val = first_non_empty([
                get_input_value(raw_row, col_lookup, "CMCID"),
                get_input_value(raw_row, col_lookup, "CMC ID"),
                get_input_value(raw_row, col_lookup, "DE2   Account number"),
            ])
            if val:
                result.iat[row_idx, col_pos["CMCID"]] = val

        # 3) DESCRIPTION: Description + "-" + (Authorization oppure AuthType)
        if has_desc:
            desc_val = get_input_value(raw_row, col_lookup, "Description")
            auth_val = first_non_empty([
                get_input_value(raw_row, col_lookup, "Authorization"),
                get_input_value(raw_row, col_lookup, "AuthType"),
            ])
            if desc_val and auth_val:
                val = f"{desc_val}-{auth_val}"
            else:
                val = desc_val or auth_val
            if val:
                result.iat[row_idx, col_pos["DESCRIPTION"]] = val

        # Lettura della DESCRIPTION finale per Transaction type, DE26 e DE 22—POS Entry Mode
        final_desc = clean_str(result.iat[row_idx, col_pos["DESCRIPTION"]])
        tx_type_derived, mcc_derived = classify_from_description(final_desc)
        pos_entry_mode = derive_pos_entry_mode(final_desc)

        # 4) Transaction type
        if tx_type_derived:
            result.iat[row_idx, col_pos["Transaction type"]] = tx_type_derived

        # 5) DE4   Transaction amount & 6) DE5   Settlement amount:
        # elimina zeri a sinistra; se presente separatore decimale moltiplica per 100
        if has_de4:
            de4_norm = normalize_amount(get_input_value(raw_row, col_lookup, "DE4"))
            if de4_norm:
                result.iat[row_idx, col_pos["DE4   Transaction amount"]] = de4_norm
                result.iat[row_idx, col_pos["DE5   Settlement amount"]] = de4_norm
        else:
            for amt_col in ("DE4   Transaction amount", "DE5   Settlement amount"):
                cur_val = clean_str(result.iat[row_idx, col_pos[amt_col]])
                if cur_val:
                    result.iat[row_idx, col_pos[amt_col]] = normalize_amount(cur_val)

        # 7) DE6   Cardholder billing amount:
        # elimina zeri a sinistra; se presente separatore decimale moltiplica per 100
        if has_de6:
            de6_norm = normalize_amount(get_input_value(raw_row, col_lookup, "DE6"))
            if de6_norm:
                result.iat[row_idx, col_pos["DE6   Cardholder billing amount"]] = de6_norm
        else:
            cur_de6 = clean_str(result.iat[row_idx, col_pos["DE6   Cardholder billing amount"]])
            if cur_de6:
                result.iat[row_idx, col_pos["DE6   Cardholder billing amount"]] = normalize_amount(cur_de6)

        # 8) DE26  Card Acceptor Business Code (MCC):
        # La derivazione da DESCRIPTION sovrascrive un eventuale valore/carattere presente.
        # Se DESCRIPTION non contiene parole chiave, usa DE18 (trattando '-' come vuoto).
        de18_val = get_input_value(raw_row, col_lookup, "DE18") if has_de18 else ""
        if de18_val == "-":
            de18_val = ""
        if mcc_derived:
            result.iat[row_idx, col_pos["DE26  Card Acceptor Business Code (MCC)"]] = mcc_derived
        elif de18_val:
            result.iat[row_idx, col_pos["DE26  Card Acceptor Business Code (MCC)"]] = de18_val

        # 9) DE49  Transaction currency code & 10) DE50  Reconciliation currency code: DE49
        if has_de49:
            val = get_input_value(raw_row, col_lookup, "DE49")
            if val:
                result.iat[row_idx, col_pos["DE49  Transaction currency code"]] = val
                result.iat[row_idx, col_pos["DE50  Reconciliation currency code"]] = val

        # 11) DE51  Cardholder billing currency code: DE51
        if has_de51:
            val = get_input_value(raw_row, col_lookup, "DE51")
            if val:
                result.iat[row_idx, col_pos["DE51  Cardholder billing currency code"]] = val

        # 12) DE43 S6 Country code: ACQCountry oppure ultimi 3 caratteri di TestName
        if has_country_src:
            acq_country = get_input_value(raw_row, col_lookup, "ACQCountry")
            test_name = get_input_value(raw_row, col_lookup, "TestName")
            if acq_country:
                val = acq_country
            elif len(test_name) >= 3:
                val = test_name[-3:]
            else:
                val = ""
            if val:
                result.iat[row_idx, col_pos["DE43 S6 Country code"]] = val

        # 13) DE 22—POS Entry Mode
        if pos_entry_mode:
            result.iat[row_idx, col_pos["DE 22—POS Entry Mode"]] = pos_entry_mode

        # 14) DE38  Approval code: 1° token separato da spazi da Evidenze, oppure DE38
        if has_de38_src:
            evidenze_raw_de38 = get_input_value(raw_row, col_lookup, "Evidenze")
            de38_raw = get_input_value(raw_row, col_lookup, "DE38")
            val = split_token(evidenze_raw_de38, 0) if evidenze_raw_de38 else de38_raw
            if val:
                result.iat[row_idx, col_pos["DE38  Approval code"]] = val

        # 15) DE43  Card acceptor name and location: ACQName oppure TestName
        if has_de43_src:
            val = first_non_empty([
                get_input_value(raw_row, col_lookup, "ACQName"),
                get_input_value(raw_row, col_lookup, "TestName"),
            ])
            if val:
                result.iat[row_idx, col_pos["DE43  Card acceptor name and location"]] = val

        # 16) DE63  Transaction life cycle ID: TRAN ID oppure DE63 + primi 4 caratteri di DE7
        if has_de63_src:
            tran_id = get_input_value(raw_row, col_lookup, "TRAN ID")
            de63_raw = get_input_value(raw_row, col_lookup, "DE63")
            de7_raw = get_input_value(raw_row, col_lookup, "DE7")
            if tran_id:
                val = tran_id
            elif de63_raw and de7_raw:
                val = f"{de63_raw}{de7_raw[:4]}"
            elif de63_raw:
                val = de63_raw
            else:
                val = ""
            if val:
                result.iat[row_idx, col_pos["DE63  Transaction life cycle ID"]] = val

    return result


# ==============================================================================
# PIPELINE PRINCIPALE
# ==============================================================================
def process_excel_files(input_dir: Path, output_dir: Path) -> Path | None:
    if not input_dir.exists():
        raise FileNotFoundError(f"Cartella di input non trovata: {input_dir.resolve()}")

    excel_files = sorted(
        f for f in input_dir.iterdir()
        if f.is_file()
        and f.suffix.lower() in {".xlsx", ".xls", ".xlsm"}
        and not f.name.startswith("~$")
    )

    if not excel_files:
        print(f"Nessun file Excel trovato in: {input_dir.resolve()}")
        return None

    mappable_columns = [col for col in OUTPUT_COLUMNS if col != "SOURCE"]
    dataframes = []

    for file_path in excel_files:
        print(f"Elaborazione: {file_path.name}")
        df_raw = pd.read_excel(file_path, header=0, dtype=str, keep_default_na=False)

        if df_raw.empty:
            print(f"  [AVVISO] File privo di righe dati: {file_path.name}. Saltato.")
            continue

        # Step 1: copia colonne con stesso nome
        rename_map = build_column_mapping(list(df_raw.columns), mappable_columns)
        matched_step1 = list(rename_map.keys())

        # Verifica presenza di colonne utili per lo Step 2
        col_lookup = build_ci_lookup(df_raw)
        matched_step2 = [c for c in STEP2_INPUT_COLS if normalize_header_ci(c) in col_lookup]

        if not matched_step1 and not matched_step2:
            print(f"  [AVVISO] Nessuna colonna utile trovata in {file_path.name}. Saltato.")
            continue

        if matched_step1:
            df_filtered = df_raw[matched_step1].rename(columns=rename_map)
        else:
            df_filtered = pd.DataFrame(index=df_raw.index)

        df_aligned = df_filtered.reindex(columns=OUTPUT_COLUMNS, fill_value="")

        # Step 2: trasformazioni e regole derivate
        df_final = apply_step2_rules(df_raw, df_aligned, col_lookup, file_path)

        dataframes.append(df_final)
        print(
            f"  -> Righe lette: {len(df_final)} | "
            f"Colonne Step 1: {len(matched_step1)} | "
            f"Colonne Step 2 rilevate: {len(matched_step2)}"
        )

    if not dataframes:
        print("Nessun dato valido da esportare.")
        return None

    final_df = pd.concat(dataframes, ignore_index=True).replace({"": None})

    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = output_dir / f"{timestamp}-MVI_OUTPUT.xlsx"

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        final_df.to_excel(writer, index=False, sheet_name="MVI_OUTPUT")
        ws = writer.sheets["MVI_OUTPUT"]

        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.number_format = "@"
                if cell.value is not None:
                    cell.value = str(cell.value)

        for col_idx, col_name in enumerate(OUTPUT_COLUMNS, start=1):
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = max(len(col_name) + 3, 15)

    print(f"\nFile generato con successo: {output_path.resolve()}")
    print(f"Totale righe esportate: {len(final_df)}")
    return output_path


if __name__ == "__main__":
    process_excel_files(INPUT_DIR, OUTPUT_DIR)