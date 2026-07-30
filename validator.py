"""
validator.py – Valideert een genormaliseerde DataFrame vóór XML-generatie.
"""
import pandas as pd

REQUIRED_COLUMNS = ['journal', 'entry', 'headerdate', 'glaccount', 'amount']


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


MAX_ROUNDING_DIFF = 1.00  # Maximaal toegestaan afrondingsverschil als rekening is ingesteld


def validate(df: pd.DataFrame, rounding_account: str = '') -> tuple:
    """
    Valideer een genormaliseerde DataFrame.

    Als rounding_account is opgegeven, wordt een afrondingsverschil tot MAX_ROUNDING_DIFF
    als waarschuwing gerapporteerd in plaats van als fout.
    Geeft een tuple terug van (errors: list, warnings: list).
    Errors blokkeren XML-generatie; warnings zijn informatief.
    """
    errors = []
    warnings = []

    # 1. Verplichte kolommen aanwezig
    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        for col in missing:
            errors.append(f"Verplichte kolom ontbreekt: '{col}'")
        return errors, warnings

    # 2. Per-rij validaties
    for idx, row in df.iterrows():
        rnum = idx + 2  # Excel-rijnummer (1-based header + 1)

        if _is_empty(row.get('entry')):
            errors.append(f"Rij {rnum}: Entry is leeg")

        if _is_empty(row.get('glaccount')):
            errors.append(f"Rij {rnum}: GLAccount is leeg")

        # Amount moet numeriek zijn
        amount_str = str(row.get('amount', '')).replace(',', '.').strip()
        if _is_empty(row.get('amount')):
            errors.append(f"Rij {rnum}: Amount is leeg")
        else:
            try:
                float(amount_str)
            except ValueError:
                errors.append(f"Rij {rnum}: Amount '{row.get('amount')}' is geen geldig getal")

        # Datum moet parseerbaar zijn
        date_val = row.get('headerdate', '')
        if _is_empty(date_val):
            errors.append(f"Rij {rnum}: Headerdate is leeg")
        elif not _try_parse_date(str(date_val)):
            errors.append(f"Rij {rnum}: Headerdate '{date_val}' heeft een onbekend datumformaat")

        # FinYear en FinPeriod moeten numeriek zijn
        for field in ('finyear', 'finperiod'):
            val = str(row.get(field, '')).strip()
            if not _is_empty(val):
                try:
                    int(float(val))
                except ValueError:
                    errors.append(f"Rij {rnum}: {field} '{val}' is geen geldig getal")

    # Stop hier als er al rij-fouten zijn, per-entry checks zijn dan niet zinvol
    if errors:
        return errors, warnings

    # 3. Per-entry validaties
    for entry_id, group in df.groupby('entry'):
        # Minimaal 2 regels per boeking
        if len(group) < 2:
            errors.append(
                f"Entry {entry_id}: minimaal 2 boekingsregels vereist (heeft {len(group)})"
            )

        # Som van bedragen moet 0 zijn (balans)
        try:
            total = sum(float(str(v).replace(',', '.')) for v in group['amount'])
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
            pass  # Al afgevangen per rij

        # Waarschuwing als dagboekcode of periode wisselt binnen dezelfde entry
        if group['journal'].nunique() > 1:
            warnings.append(f"Entry {entry_id}: meerdere dagboekcodes binnen één boeking")
        if group['finperiod'].nunique() > 1:
            warnings.append(f"Entry {entry_id}: meerdere periodes binnen één boeking")

    return errors, warnings
