"""
converter.py – Leest Excel/CSV bronbestanden en genereert Exact Online GLTransactions XML.
"""
import pandas as pd
from datetime import datetime
import xml.etree.ElementTree as ET
from xml.dom import minidom


# Mapping van bekende kolomnamen (lowercase, zonder spaties) naar interne namen
COLUMN_ALIASES = {
    'journal': 'journal',
    'finyear': 'finyear',
    'boekjaar': 'finyear',
    'finperiod': 'finperiod',
    'finperiode': 'finperiod',
    'periode': 'finperiod',
    'entry': 'entry',
    'boeking': 'entry',
    'currency': 'currency',
    'valuta': 'currency',
    'headerdate': 'headerdate',
    'datum': 'headerdate',
    'date': 'headerdate',
    'glaccount': 'glaccount',
    'grootboek': 'glaccount',
    'grootboekrekening': 'glaccount',
    'linedescription': 'linedescription',
    'regelomschrijving': 'linedescription',
    'omschrijving': 'linedescription',
    'description': 'linedescription',
    'amount': 'amount',
    'bedrag': 'amount',
    'costcenter': 'costcenter',
    'kostenplaats': 'costcenter',
    'costunit': 'costunit',
    'kostendrager': 'costunit',
    'headerdescription': 'headerdescription',
    'koptekst': 'headerdescription',
    'headeromschrijving': 'headerdescription',
}

# Datumformaten die worden geprobeerd bij conversie
DATE_FORMATS = (
    '%m/%d/%Y',
    '%d/%m/%Y',
    '%Y-%m-%d',
    '%d-%m-%Y',
    '%m-%d-%Y',
    '%Y/%m/%d',
    '%d.%m.%Y',
    '%Y%m%d',
)


def _parse_amount(value) -> float:
    """Parse een bedrag; ondersteunt Europees (2.453,00) en Amerikaans (2453.00) formaat."""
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


def _merge_debit_credit_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    Verwerk CSV-bestanden met aparte debet- en creditkolommen.

    Detecteert een onbenoemde 6e kolom als creditkolom (zoals in salarisoverzichten).
    - Rijen met zowel debet als credit gevuld → verwijderd (subtotaalregels).
    - Rijen met alleen credit → bedrag wordt negatief.
    - Lege rijen (geen beschrijving én geen GLAccount) → verwijderd.
    """
    cols = df.columns.tolist()
    if len(cols) < 6:
        return df

    credit_col = cols[5]
    if not (str(credit_col).startswith('Unnamed:') or str(credit_col).strip() == ''):
        return df

    debit_col = cols[4]

    def _nonempty(val):
        return str(val).strip() not in ('', 'nan', 'NaN', 'None')

    debit_filled = df[debit_col].apply(_nonempty)
    credit_filled = df[credit_col].apply(_nonempty)

    # Verwijder subtotaalregels (beide kolommen gevuld)
    df = df[~(debit_filled & credit_filled)].copy()

    # Verwijder lege regels (geen beschrijving én geen GLAccount)
    has_desc = df[cols[0]].apply(_nonempty)
    has_acct = df[cols[1]].apply(_nonempty)
    df = df[has_desc | has_acct].copy()

    # Merge debet en credit naar één bedragkolom
    def _merge(row):
        d = str(row[debit_col]).strip()
        c = str(row[credit_col]).strip()
        d_ok = d not in ('', 'nan', 'NaN', 'None')
        c_ok = c not in ('', 'nan', 'NaN', 'None')
        if d_ok:
            return d
        if c_ok:
            c_clean = c.lstrip('-').strip()
            return f'-{c_clean}'
        return None

    df[debit_col] = df.apply(_merge, axis=1)
    df = df[df[debit_col].notna()].copy()

    # Verwijder alle onbenoemde extra kolommen
    unnamed = [c for c in cols[5:] if str(c).startswith('Unnamed:') or str(c).strip() == '']
    df = df.drop(columns=unnamed, errors='ignore')

    return df


def read_file(filepath: str) -> pd.DataFrame:
    """Lees een Excel (.xlsx, .xls) of CSV-bestand in als DataFrame."""
    lower = filepath.lower()
    if lower.endswith('.csv'):
        # Detecteer het scheidingsteken via de eerste niet-lege regel
        with open(filepath, encoding='utf-8', errors='replace') as fh:
            first_line = ''
            for line in fh:
                if line.strip():
                    first_line = line
                    break
        sep = ';' if first_line.count(';') >= first_line.count(',') else ','
        df = pd.read_csv(filepath, sep=sep, dtype=str)
        df = _merge_debit_credit_columns(df)
    elif lower.endswith('.xls'):
        df = pd.read_excel(filepath, dtype=str, engine='xlrd')
    else:
        df = pd.read_excel(filepath, dtype=str, engine='openpyxl')

    return df


def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Normaliseer kolomnamen naar interne standaardnamen."""
    rename = {}
    for col in df.columns:
        key = col.strip().lower().replace(' ', '').replace('_', '').replace('-', '')
        if key in COLUMN_ALIASES:
            rename[col] = COLUMN_ALIASES[key]

    df = df.rename(columns=rename)

    # Verwijder witruimte uit alle tekstkolommen
    for col in df.select_dtypes(include='object').columns:
        df[col] = df[col].str.strip()

    return df


def _parse_date(date_str) -> str:
    """Converteer een datumwaarde naar ISO-formaat YYYY-MM-DD."""
    if pd.isna(date_str):
        raise ValueError("Datum is leeg")
    s = str(date_str).strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).strftime('%Y-%m-%d')
        except ValueError:
            continue
    raise ValueError(f"Ongeldig datumformaat: '{s}'")


def _clean_numeric_str(value: str) -> str:
    """Verwijder '.0' suffix uit numerieke strings (bijv. '4000.0' → '4000')."""
    s = str(value).strip()
    if s.endswith('.0'):
        return s[:-2]
    return s


def _add_text(parent: ET.Element, tag: str, value: str) -> ET.Element:
    """Voeg een tekst-subelement toe aan een parent element."""
    el = ET.SubElement(parent, tag)
    el.text = value
    return el


def _is_empty(value) -> bool:
    """Controleer of een waarde leeg of NaN is."""
    if value is None:
        return True
    s = str(value).strip()
    return s == '' or s.lower() == 'nan'


def _add_amount_element(parent: ET.Element, amount: float, currency: str = 'EUR') -> ET.Element:
    """
    Voeg een <Amount> element toe in het door Exact vereiste formaat:
      <Amount>
        <Currency code="EUR"/>
        <Value>2453.00</Value>
      </Amount>
    """
    amt = ET.SubElement(parent, 'Amount')
    ET.SubElement(amt, 'Currency').set('code', currency)
    _add_text(amt, 'Value', f'{amount:.2f}')
    return amt


def _add_transaction_line(
    trans: ET.Element, row, df: pd.DataFrame, currency: str
) -> None:
    """
    Voeg één <GLTransactionLine> toe aan een GLTransaction element.
    Volgorde van child-elementen is strikt conform het Exact XSD:
      Date → GLAccount (code attribuut) → Description → Costcenter → Costunit → Amount
    """
    line = ET.SubElement(trans, 'GLTransactionLine')

    _add_text(line, 'Date', _parse_date(row['headerdate']))

    # GLAccount als attribuut: <GLAccount code="4000"/>
    ET.SubElement(line, 'GLAccount').set('code', _clean_numeric_str(row['glaccount']))

    if 'linedescription' in df.columns and not _is_empty(row.get('linedescription')):
        _add_text(line, 'Description', str(row['linedescription']).strip())

    # Costcenter en Costunit komen VOOR Amount (vereiste volgorde XSD)
    if 'costcenter' in df.columns and not _is_empty(row.get('costcenter')):
        ET.SubElement(line, 'Costcenter').set('code', str(row['costcenter']).strip())

    if 'costunit' in df.columns and not _is_empty(row.get('costunit')):
        ET.SubElement(line, 'Costunit').set('code', _clean_numeric_str(row['costunit']))

    amount = _parse_amount(row['amount'])
    _add_amount_element(line, amount, currency)


def convert_to_xml(df: pd.DataFrame, rounding_account: str = '',
                   header_description: str = '', header_date: str = '',
                   currency: str = 'EUR', entry_nr: str = '',
                   journal: str = '', finyear: str = '', finperiod: str = '') -> str:
    """
    Converteer een genormaliseerde DataFrame naar een Exact GLTransactions XML-string.

    Groepeert rijen op 'entry', elke groep wordt één GLTransaction.
    Elke rij binnen een groep wordt één GLTransactionLine.
    Als rounding_account is opgegeven, wordt een eventueel verschil automatisch
    als extra afrondingsregel op die rekening weggeboekt.

    Ontbrekende kolommen kunnen via UI-parameters worden aangevuld:
    entry_nr, journal, header_date, currency, finyear, finperiod, header_description.
    """
    df = df.copy()

    # Inject UI-overrides als kolommen ontbreken
    if 'entry' not in df.columns and entry_nr:
        df['entry'] = entry_nr
    if 'journal' not in df.columns and journal:
        df['journal'] = journal
    if 'headerdate' not in df.columns and header_date:
        df['headerdate'] = header_date
    if 'finyear' not in df.columns and finyear:
        df['finyear'] = finyear
    if 'finperiod' not in df.columns and finperiod:
        df['finperiod'] = finperiod

    # Als de CSV een 'headerdescription'-kolom heeft maar geen 'linedescription',
    # én er is een UI-koptekst opgegeven: gebruik de CSV-kolom als regelomschrijving.
    if ('headerdescription' in df.columns and 'linedescription' not in df.columns
            and header_description):
        df = df.rename(columns={'headerdescription': 'linedescription'})

    # Zet de UI-koptekst als headerdescription als die nog ontbreekt
    if 'headerdescription' not in df.columns and header_description:
        df['headerdescription'] = header_description

    root = ET.Element('eExact')
    root.set('xmlns:xsi', 'http://www.w3.org/2001/XMLSchema-instance')
    root.set('xsi:noNamespaceSchemaLocation', 'eExact-XML.xsd')
    gl_transactions = ET.SubElement(root, 'GLTransactions')

    for entry_id, group in df.groupby('entry', sort=False):
        first = group.iloc[0]

        trans = ET.SubElement(gl_transactions, 'GLTransaction')
        trans.set('entry', _clean_numeric_str(entry_id))

        # Journal als attribuut: <Journal code="80"/>
        ET.SubElement(trans, 'Journal').set('code', str(first['journal']).strip())
        _add_text(trans, 'Date', _parse_date(first['headerdate']))

        if 'finyear' in df.columns and not _is_empty(first.get('finyear')):
            _add_text(trans, 'FinYear', str(int(float(str(first['finyear']).strip()))))
        if 'finperiod' in df.columns and not _is_empty(first.get('finperiod')):
            _add_text(trans, 'FinPeriod', str(int(float(str(first['finperiod']).strip()))))

        if 'headerdescription' in df.columns and not _is_empty(first.get('headerdescription')):
            _add_text(trans, 'Description', str(first['headerdescription']).strip())

        # Bepaal valuta: lees uit CSV-kolom 'currency', anders UI-waarde, anders EUR
        currency_code = currency or 'EUR'
        if 'currency' in df.columns and not _is_empty(first.get('currency')):
            currency_code = str(first['currency']).strip()

        for _, row in group.iterrows():
            _add_transaction_line(trans, row, df, currency_code)

        # Boek eventuele onbalans weg op de afrondingsrekening
        if rounding_account:
            total = sum(_parse_amount(r) for r in group['amount'])
            if abs(total) > 0.001:
                correction = -round(total, 2)
                rline = ET.SubElement(trans, 'GLTransactionLine')
                _add_text(rline, 'Date', _parse_date(first['headerdate']))
                # GLAccount als attribuut
                ET.SubElement(rline, 'GLAccount').set('code', rounding_account.strip())
                _add_text(rline, 'Description', 'Afronding')
                _add_amount_element(rline, correction, currency_code)

    # Formatteer XML leesbaar
    xml_bytes = ET.tostring(root, encoding='unicode')
    dom = minidom.parseString(xml_bytes)
    pretty = dom.toprettyxml(indent='  ', encoding='utf-8').decode('utf-8')

    # Verwijder lege regels die minidom toevoegt
    lines = [line for line in pretty.splitlines() if line.strip()]
    return '\n'.join(lines) + '\n'
