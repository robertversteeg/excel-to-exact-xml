"""
validator.py – Valideert een genormaliseerde DataFrame vóór XML-generatie.
"""
import pandas as pd

REQUIRED_COLUMNS_BASE = ['glaccount', 'amount']

MAX_ROUNDING_DIFF = 1.00  # Maximaal toegestaan afrondingsverschil als rekening is ingesteld


def _is_empty(value) -> bool:
    """Controleer of een waarde leeg of NaN is."""
    if value is None:
        return True
    return str(value).strip() == '' or str(value).strip().lower() == 'nan'


def _try_parse_date(date_str: str) -> bool:
    """Controleer of een datumstring parseerbaar is."""
    from datetime import datetime
    formats = ('%m/%d/%Y', '%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%m-%d-%Y', '%Y/%m/%d', '%d.%m.%Y')
    for fmt in formats:
        try:
            datetime.strptime(str(date_str).strip(), fmt)
            return True
        except ValueError:
            continue
    return False


def _parse_amount_str(value: str) -> float:
    """Parse een bedrag string; ondersteunt Europees (2.453,00) en Amerikaans (2453.00) formaat."""
    s = str(value).strip().replace(' ', '')
    if not s or s.lower() == 'nan':
        raise ValueError("Leeg bedrag")
    if ',' in s and '.' in s:
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif ',' in s:
        s = s.replace(',', '.')
    return float(s)


def validate(df: pd.DataFrame, rounding_account: str = '',
             journal: str = '', entry: str = '', header_date: str = '',
             finyear: str = '', finperiod: str = '') -> tuple:
    """
    Valideer een genormaliseerde DataFrame.

    Velden die via UI-overrides worden aangeleverd (journal, entry, header_date)
    hoeven niet als kolom in het bestand aanwezig te zijn.
    Geeft een tuple terug van (errors: list, warnings: list).
    """
    errors = []
    warnings = []

    # 1. Verplichte kolommen – sla over als UI-override opgegeven is
    required = list(REQUIRED_COLUMNS_BASE)
    if not (journal.strip() or 'journal' in df.columns):
        required.append('journal')
    if not (entry.strip() or 'entry' in df.columns):
        required.append('entry')
    if not (header_date.strip() or 'headerdate' in df.columns):
        required.append('headerdate')

    missing = [col for col in required if col not in df.columns]
    if missing:
        for col in missing:
            errors.append(f"Verplichte kolom ontbreekt: '{col}'")
        return errors, warnings

    # 2. Per-rij validaties
    for idx, row in df.iterrows():
        rnum = idx + 2  # Excel-rijnummer (1-based header + 1)

        if 'entry' in df.columns and _is_empty(row.get('entry')):
            errors.append(f"Rij {rnum}: Entry is leeg")

        if _is_empty(row.get('glaccount')):
            errors.append(f"Rij {rnum}: GLAccount is leeg")

        amount_val = row.get('amount', '')
        if _is_empty(amount_val):
            errors.append(f"Rij {rnum}: Amount is leeg")
        else:
            try:
                _parse_amount_str(str(amount_val))
            except ValueError:
                errors.append(f"Rij {rnum}: Amount '{amount_val}' is geen geldig getal")

        if 'headerdate' in df.columns:
            date_val = row.get('headerdate', '')
            if _is_empty(date_val):
                errors.append(f"Rij {rnum}: Headerdate is leeg")
            elif not _try_parse_date(str(date_val)):
                errors.append(f"Rij {rnum}: Headerdate '{date_val}' heeft een onbekend datumformaat")

        for field in ('finyear', 'finperiod'):
            val = str(row.get(field, '')).strip()
            if not _is_empty(val):
                try:
                    int(float(val))
                except ValueError:
                    errors.append(f"Rij {rnum}: {field} '{val}' is geen geldig getal")

    # Valideer datum-override als er geen headerdate-kolom is
    if header_date and 'headerdate' not in df.columns:
        if not _try_parse_date(header_date):
            errors.append(f"Datum '{header_date}' heeft een onbekend datumformaat")

    if errors:
        return errors, warnings

    # 3. Per-entry validaties
    if 'entry' in df.columns:
        entry_groups = list(df.groupby('entry'))
    else:
        entry_groups = [(entry or '1', df)]

    for entry_id, group in entry_groups:
        if len(group) < 2:
            errors.append(
                f"Entry {entry_id}: minimaal 2 boekingsregels vereist (heeft {len(group)})"
            )

        try:
            total = sum(_parse_amount_str(str(v)) for v in group['amount'])
            if abs(total) > 0.001:
                if rounding_account and abs(total) <= MAX_ROUNDING_DIFF:
                    warnings.append(
                        f"Entry {entry_id}: verschil van {total:.2f} wordt weggeboekt op "
                        f"rekening {rounding_account} (Afronding)"
                    )
                else:
                    errors.append(
                        f"Entry {entry_id}: som van bedragen is niet 0.00 (som = {total:.2f})"
                        + (f" – verschil te groot voor automatische afronding (max {MAX_ROUNDING_DIFF:.2f})" if rounding_account else "")
                    )
        except (ValueError, TypeError):
            pass

        if 'journal' in df.columns and group['journal'].nunique() > 1:
            warnings.append(f"Entry {entry_id}: meerdere dagboekcodes binnen één boeking")
        if 'finperiod' in df.columns and group['finperiod'].nunique() > 1:
            warnings.append(f"Entry {entry_id}: meerdere periodes binnen één boeking")

    return errors, warnings
