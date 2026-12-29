#!/usr/bin/env python3
"""Process one POSP insurer Excel file into the consolidated master workbook.

You manually provide the insurer name and ONE source file path on the command line.
The insurer name selects the source-header mapping from POSP_Mapping_Fields_2026_12_21.xlsx.
Only Master Sheet1 is updated. No folder scanning or multi-file processing is performed.

Install dependencies:
    python -m pip install openpyxl xlrd==2.0.1

Examples:
    python process_posp_policies.py --insurer "POSP-HDFC Ergo" --file "/path/HDFC.xlsx" --dry-run
    python process_posp_policies.py --insurer "POSP-Reliance" --file "/path/Reliance.xls"
    python process_posp_policies.py --list-insurers
"""
from __future__ import annotations

import argparse
import csv
import logging
import re
import shutil
import sys
import warnings
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Optional

from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import from_excel

# -----------------------------------------------------------------------------
# CONFIGURATION - change these paths if your folder or filenames change.
# -----------------------------------------------------------------------------
BASE_DIR = Path('/Users/rohit/JIBL_POSP')
MAPPING_FILE = BASE_DIR / 'POSP_Mapping_Fields_Master_Aligned_BAGIC_Updated.xlsx'
MASTER_FILE = BASE_DIR / 'conslited header map (1).xlsx'
MAPPING_SHEET = 'Sheet0'
MASTER_SHEET = 'Sheet1'

LOG = logging.getLogger('posp_import')

DATE_FIELDS = {
    'Policy_Issue_Date', 'Policy_Start_Date', 'Policy_Expiry_Date',
    'Registration_Date'
}
PREMIUM_FIELDS = {
    'OD_Premium', 'TP_Premium', 'CPA_Personal_Accident',
    'Addon_Premium', 'Net_Premium', 'GST', 'Gross Premium'
}

# Normalized mapping-workbook field label -> exact master workbook header.
CANONICAL_FIELDS = {
    'name': 'Name',
    'policyno': 'Policy_No',
    'finalregistrationno': 'Final_Registration_No',
    'policyissuedate': 'Policy_Issue_Date',
    'month': 'Month',
    'product': 'Product',
    'subproduct': 'Sub_product',
    'jiblproduct': 'JIBL_Product',
    'policyplan': 'Policy_Plan',
    'odpremium': 'OD_Premium',
    'tppremium': 'TP_Premium',
    'cpapersonalaccident': 'CPA_Personal_Accident',
    'addonpremium': 'Addon_Premium',
    'netpremium': 'Net_Premium',
    'gst': 'GST',
    'grosspremium': 'Gross Premium',
    'make': 'Make',
    'model': 'Model',
    'vehicletype': 'Vehicle_Type',
    'fueltype': 'Fuel_Type',
    'vehicleweightgross': 'Vehicle_Weight_Gross',
    'cubiccapacity': 'Cubic_Capacity',
    'rtolocation': 'RTO_Location',
    'rtostate': 'RTO_State',
    'businesstype': 'Business_Type',
    'policystartdate': 'Policy_Start_Date',
    'policyexpirydate': 'Policy_Expiry_Date',
    'insuredname': 'Insured_Name',
    'contactno': 'Contact_No',
    'customeremailid': 'Customer_Email_ID',
    'address': 'Address',
    'pincode': 'Pin_Code',
    'sumassuredidv': 'Sum_Assured_IDV',
    'vehicleregistrationno': 'Vehicle_Registration_No',
    'vehicleengineno': 'Vehicle_Engine_No',
    'vehiclechassisno': 'Vehicle_Chassis_No',
    'registrationdate': 'Registration_Date',
    'rtocode': 'RTO_Code',
    'additionalpolicyno': 'Additional_Policy_No',
    'createdtime': 'Created Time',
    'modifiedtime': 'Modified Time',
    'insurermis': 'Insurer mis',
    'vehiclemfgyear': 'Vehicle_Mfg_Year',
}

# Rules retained from the original Deluge function.
SPECIAL_INSURER_RULES = {
    'pospbagic': 'bagic',
    'posphdfergo': 'hdfc',
    'pospreliance': 'reliance',
    'pospmagma': 'magma',
    'pospfg': 'fg',
    'pospzurichkotak': 'zurich_kotak',
    'pospchola': 'chola',
    'pospsbi': 'sbi',
}


def norm(value: Any) -> str:
    """Normalize labels for case/space/punctuation-insensitive comparisons."""
    return re.sub(r'[^a-z0-9]+', '', str(value or '').casefold())


def blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def as_text(value: Any) -> Optional[str]:
    if blank(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def to_decimal(value: Any) -> Optional[Decimal]:
    if blank(value):
        return None
    try:
        raw = str(value).strip().replace(',', '').replace('\u20b9', '')
        if raw.startswith('(') and raw.endswith(')'):
            raw = '-' + raw[1:-1]
        return Decimal(raw)
    except (InvalidOperation, ValueError, TypeError):
        return None


def rounded(value: Optional[Decimal]) -> Optional[int]:
    if value is None:
        return None
    return int(value.quantize(Decimal('1'), rounding=ROUND_HALF_UP))


def parse_date(value: Any, epoch=None) -> Optional[date]:
    """Convert Excel serials and common insurer date strings to date objects."""
    if blank(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        try:
            parsed = from_excel(float(value), epoch=epoch) if epoch else from_excel(float(value))
            if isinstance(parsed, datetime):
                return parsed.date()
            return parsed if isinstance(parsed, date) else None
        except Exception:
            return None
    raw = str(value).strip()
    formats = (
    # Year-first date/time
    '%Y-%m-%d %H:%M:%S',
    '%Y-%m-%d %H:%M',

    # Day-first date/time
    '%d/%m/%Y %H:%M:%S',
    '%d/%m/%Y %H:%M',
    '%d-%m-%Y %H:%M:%S',
    '%d-%m-%Y %H:%M',

    # Month-first date/time
    '%m/%d/%Y %H:%M:%S',
    '%m/%d/%Y %H:%M',

    # Existing date-only formats
    '%Y-%m-%d',
    '%d/%m/%Y',
    '%d-%m-%Y',
    '%m/%d/%Y',
    '%d %b %Y',
    '%d %B %Y',
    '%b %d, %Y',
    '%B %d, %Y',
    '%d/%m/%y',
    '%d-%b-%Y',
    '%d.%m.%Y'
)
    for fmt in formats:
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(raw.replace('Z', '+00:00')).date()
    except ValueError:
        return None


def month_label(value: Optional[date]) -> Optional[str]:
    return f"{value.strftime('%B')}'{value.year}" if value else None


def policy_norm(value: Any) -> str:
    return (as_text(value) or '').replace("'", '').strip()


def reg_norm(value: Any) -> str:
    return re.sub(r'[\s-]+', '', as_text(value) or '').upper()


def duplicate_key(record: dict) -> Optional[tuple]:
    """Duplicate key follows the Deluge policy + registration + net premium logic."""
    policy = policy_norm(record.get('Policy_No'))
    if not policy:
        return None
    premium = to_decimal(record.get('Net_Premium'))
    registration = record.get('Final_Registration_No') or record.get('Vehicle_Registration_No')
    return (policy.casefold(), reg_norm(registration), rounded(premium) if premium is not None else 0)


def load_insurer_mappings(path: str | Path) -> list[dict]:
    path = Path(path).expanduser()
    if not path.is_file():
        raise FileNotFoundError(f'Mapping workbook not found: {path}')
    with warnings.catch_warnings():
        warnings.filterwarnings('ignore', message='Workbook contains no default style')
        wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if MAPPING_SHEET not in wb.sheetnames:
            raise ValueError(
                f"Mapping worksheet '{MAPPING_SHEET}' not found. Available: {wb.sheetnames}"
            )
        ws = wb[MAPPING_SHEET]
        headers = [as_text(cell.value) for cell in ws[1]]
        if 'Insurance Company' not in headers:
            raise ValueError("Mapping workbook must contain an 'Insurance Company' column.")
        insurer_col = headers.index('Insurance Company')
        mappings = []
        for values in ws.iter_rows(min_row=2, values_only=True):
            insurer = as_text(values[insurer_col] if insurer_col < len(values) else None)
            if not insurer:
                continue
            field_map = {}
            # Columns A:L contain CRM metadata; mapping columns begin at M.
            for col_idx, label in enumerate(headers):
                if col_idx < 12 or not label or col_idx >= len(values):
                    continue
                source_header = as_text(values[col_idx])
                if not source_header or source_header == '-':
                    continue
                target = norm(label)
                if target in CANONICAL_FIELDS:
                    field_map[target] = source_header
            mappings.append({'insurer': insurer, 'fields': field_map})
        return mappings
    finally:
        wb.close()


def get_available_insurers(mapping_file: str | Path = MAPPING_FILE) -> list[str]:
    return [item['insurer'] for item in load_insurer_mappings(mapping_file)]


def select_insurer_mapping(insurer_name: str, mappings: list[dict]) -> dict:
    matches = [item for item in mappings if norm(item['insurer']) == norm(insurer_name)]
    if len(matches) != 1:
        available = ', '.join(item['insurer'] for item in mappings)
        raise ValueError(
            f"Selected insurer '{insurer_name}' was not found uniquely. "
            f'Available insurers: {available}'
        )
    return matches[0]


def make_source_mapping(insurer_map: dict, source_headers: list, master_header_index: dict):
    """Map target fields to source keys; supports duplicate headers as 'Header [1]'."""
    occurrences = {}
    source_lookup = {}
    totals = {}
    for header in source_headers:
        if not blank(header):
            key = norm(header)
            totals[key] = totals.get(key, 0) + 1
    for header in source_headers:
        if blank(header):
            continue
        key = norm(header)
        occurrences[key] = occurrences.get(key, 0) + 1
        occurrence = occurrences[key]
        unique_key = f"{header} [{occurrence}]" if totals[key] > 1 else header
        source_lookup.setdefault(key, []).append((unique_key, header))

    for matches in source_lookup.values():
        if len(matches) > 1:
            LOG.warning("Duplicate normalized source header detected: %s (%d occurrences)", matches[0][1], len(matches))

    result, missing = {}, []
    for target_norm, configured_source_header in insurer_map['fields'].items():
        if target_norm not in master_header_index:
            continue
        selector = re.match(r"^(.*?)\s*\[(\d+)\]\s*$", configured_source_header)
        if selector:
            matches = source_lookup.get(norm(selector.group(1)), [])
            occurrence = int(selector.group(2))
            actual_key = matches[occurrence - 1][0] if 1 <= occurrence <= len(matches) else None
        else:
            matches = source_lookup.get(norm(configured_source_header), [])
            actual_key = matches[0][0] if len(matches) == 1 else None
        if actual_key is None:
            missing.append((CANONICAL_FIELDS[target_norm], configured_source_header))
        else:
            result[target_norm] = actual_key
    if missing:
        LOG.warning('%s: %d configured source headers not found. Examples: %s', insurer_map['insurer'], len(missing), missing[:12])
    return result, missing


def build_record(source: dict, mapping: dict, insurer: str) -> dict:
    mapped = {
        CANONICAL_FIELDS[target]: source.get(source_header)
        for target, source_header in mapping.items()
        if target in CANONICAL_FIELDS
    }
    mapped['Name'] = insurer.replace('POSP-', '').replace(' Portal', '').strip()

    # Standardize mapped date and premium values.
    for field in DATE_FIELDS:
        if field in mapped and not blank(mapped[field]):
            mapped[field] = parse_date(mapped[field]) or mapped[field]
    for field in PREMIUM_FIELDS:
        if field in mapped and not blank(mapped[field]):
            number = to_decimal(mapped[field])
            if number is not None:
                mapped[field] = rounded(number)

    # Registration formatting: preserve display value and create normalized key.
    raw_registration = mapped.get('Vehicle_Registration_No')
    if not blank(raw_registration):
        mapped['Vehicle_Registration_No'] = re.sub(r'\s+', '', str(raw_registration).strip())
        # Keep an explicitly mapped final-registration source column when supplied.
        if blank(mapped.get('Final_Registration_No')):
            mapped['Final_Registration_No'] = reg_norm(raw_registration)
        else:
            mapped['Final_Registration_No'] = reg_norm(mapped['Final_Registration_No'])
    elif not blank(mapped.get('Final_Registration_No')):
        mapped['Final_Registration_No'] = reg_norm(mapped['Final_Registration_No'])

    mapped['Policy_No'] = policy_norm(mapped.get('Policy_No')) or None
    issue_date = mapped.get('Policy_Issue_Date')
    if not isinstance(issue_date, date):
        issue_date = parse_date(issue_date)
    if issue_date:
        mapped['Policy_Issue_Date'] = issue_date
        mapped['Month'] = month_label(issue_date)

    rule = SPECIAL_INSURER_RULES.get(norm(insurer))
    if rule == 'hdfc':
        # Retained from Deluge: Addon Premium = OD Premium - TP Premium.
        od = to_decimal(mapped.get('OD_Premium'))
        tp = to_decimal(mapped.get('TP_Premium'))
        mapped['Addon_Premium'] = rounded(od - tp) if od is not None and tp is not None else 0

    elif rule == 'reliance':
        # Reliance mapping has no Net Premium source header in the mapping workbook.
        # Retained from Deluge: Net Premium = OD + TP - AddOn.
        od = to_decimal(source.get('ODNetPremium'))
        tp = to_decimal(source.get('TpPremium'))
        addon = to_decimal(source.get('AddOnPremium'))
        if od is not None and tp is not None and addon is not None:
            mapped['Net_Premium'] = rounded(od + tp - addon)

    elif rule == 'magma':
        state = as_text(source.get('State'))
        district = as_text(source.get('District'))
        if state or district:
            mapped['Address'] = ' '.join(x for x in (state, district) if x)

    elif rule == 'fg':
        category = as_text(source.get('CVCategory'))
        body = as_text(source.get('BodyType'))
        if category or body:
            mapped['Vehicle_Type'] = ' - '.join(x for x in (category, body) if x)

    elif rule == 'zurich_kotak':
        net = to_decimal(mapped.get('Net_Premium'))
        od = to_decimal(mapped.get('OD_Premium'))
        if net is not None and od is not None:
            mapped['TP_Premium'] = rounded(net - od)

    # Original Deluge rounds these HDFC/Chola premiums and derives month.
    elif rule in {'chola', 'sbi'}:
        issue = mapped.get('Policy_Issue_Date')
        if not isinstance(issue, date):
            issue = parse_date(issue)
        if issue:
            mapped['Policy_Issue_Date'] = issue
            mapped['Month'] = month_label(issue)

    # BAGIC supplies Premium as Net Premium and Gross Premium (1) as gross.
    # Preserve source gross and derive GST as gross minus net.
    if rule == 'bagic':
        net = to_decimal(mapped.get('Net_Premium'))
        gross = to_decimal(mapped.get('Gross Premium'))
        if net is not None:
            mapped['Net_Premium'] = rounded(net)
        if gross is not None:
            mapped['Gross Premium'] = rounded(gross)
        if net is not None and gross is not None:
            mapped['GST'] = rounded(gross - net)
    else:
        # Existing 18% GST behaviour for the other insurers remains unchanged.
        net = to_decimal(mapped.get('Net_Premium'))
        if net is not None:
            mapped['Net_Premium'] = rounded(net)
            mapped['GST'] = rounded(net * Decimal('0.18'))
            mapped['Gross Premium'] = rounded(net + (net * Decimal('0.18')))

    return mapped


def convert_xls_to_xlsx(source_file: Path) -> Path:
    """Convert legacy .xls to a temporary .xlsx file for the common reader."""
    try:
        import xlrd
    except ImportError as exc:
        raise RuntimeError(
            "The source is .xls format. Install support using: "
            "python -m pip install xlrd==2.0.1"
        ) from exc

    legacy_wb = xlrd.open_workbook(str(source_file), on_demand=True)
    temp_path = source_file.with_name(
        f'.{source_file.stem}_converted_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx'
    )
    converted_wb = Workbook(write_only=True)
    try:
        for legacy_sheet in legacy_wb.sheets():
            sheet_title = legacy_sheet.name[:31] or 'Sheet'
            converted_ws = converted_wb.create_sheet(title=sheet_title)
            for row_idx in range(legacy_sheet.nrows):
                row_values = []
                for col_idx in range(legacy_sheet.ncols):
                    cell = legacy_sheet.cell(row_idx, col_idx)
                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        try:
                            value = xlrd.xldate.xldate_as_datetime(value, legacy_wb.datemode)
                        except Exception:
                            pass
                    elif cell.ctype == xlrd.XL_CELL_ERROR:
                        value = None
                    row_values.append(value)
                converted_ws.append(row_values)
        converted_wb.save(temp_path)
    finally:
        legacy_wb.release_resources()
        converted_wb.close()
    return temp_path


def create_backup(path: Path) -> Path:
    backup = path.with_name(
        f'{path.stem}_backup_{datetime.now():%Y%m%d_%H%M%S}{path.suffix}'
    )
    shutil.copy2(path, backup)
    return backup


def process_uploaded_file(
    uploaded_file_path: str | Path,
    insurer_name: str,
    mapping_file_path: str | Path = MAPPING_FILE,
    master_file_path: str | Path = MASTER_FILE,
    dry_run: bool = False,
    update_existing_records: bool = True,
    source_sheet_name: Optional[str] = None,
) -> dict:
    """Process exactly one insurer file and update Master Sheet1."""
    source_file = Path(uploaded_file_path).expanduser().resolve()
    mapping_file = Path(mapping_file_path).expanduser().resolve()
    master_file = Path(master_file_path).expanduser().resolve()

    if not source_file.is_file():
        raise FileNotFoundError(f'Source file not found: {source_file}')
    if source_file.suffix.casefold() not in {'.xlsx', '.xlsm', '.xls'}:
        raise ValueError('Unsupported file. Use .xls, .xlsx or .xlsm.')
    if not mapping_file.is_file():
        raise FileNotFoundError(f'Mapping workbook not found: {mapping_file}')
    if not master_file.is_file():
        raise FileNotFoundError(f'Master workbook not found: {master_file}')

    mappings = load_insurer_mappings(mapping_file)
    insurer_map = select_insurer_mapping(insurer_name, mappings)
    temp_converted = None
    workbook_to_read = source_file
    if source_file.suffix.casefold() == '.xls':
        temp_converted = convert_xls_to_xlsx(source_file)
        workbook_to_read = temp_converted

    source_wb = None
    master_wb = None
    backup_path = None
    log_rows = []
    totals = {'created': 0, 'updated': 0, 'skipped': 0, 'failed': 0}
    selected_sheet = None
    field_mapping = {}
    missing_headers = []

    try:
        with warnings.catch_warnings():
            warnings.filterwarnings('ignore', message='Workbook contains no default style')
            source_wb = load_workbook(workbook_to_read, read_only=True, data_only=True)
            master_wb = load_workbook(master_file)

        if not source_wb.sheetnames:
            raise ValueError('Source workbook contains no worksheets.')
        selected_sheet = source_sheet_name or source_wb.sheetnames[0]
        if selected_sheet not in source_wb.sheetnames:
            raise ValueError(
                f"Source worksheet '{selected_sheet}' not found. "
                f'Available worksheets: {source_wb.sheetnames}'
            )
        if MASTER_SHEET not in master_wb.sheetnames:
            raise ValueError(
                f"Master worksheet '{MASTER_SHEET}' not found. "
                f'Available worksheets: {master_wb.sheetnames}'
            )

        source_ws = source_wb[selected_sheet]
        master_ws = master_wb[MASTER_SHEET]
        source_headers = [cell.value for cell in source_ws[1]]
        if not any(not blank(header) for header in source_headers):
            raise ValueError(f"Source worksheet '{selected_sheet}' has no header row in row 1.")

        master_index = {
            norm(cell.value): col
            for col, cell in enumerate(master_ws[1], start=1)
            if not blank(cell.value)
        }
        for required in ('Policy_No', 'Final_Registration_No', 'Net_Premium'):
            if norm(required) not in master_index:
                raise ValueError(f"Master Sheet1 must contain the '{required}' header.")

        field_mapping, missing_headers = make_source_mapping(
            insurer_map, source_headers, master_index
        )
        if norm('Policy_No') not in field_mapping:
            raise ValueError(
                f"Mapping for '{insurer_name}' does not match the source file: "
                'the mapped Policy_No source header was not found. Check the insurer selection.'
            )
        if norm('Net_Premium') not in field_mapping and norm(insurer_name) != norm('POSP-Reliance'):
            raise ValueError(
                f"Mapping for '{insurer_name}' does not contain a usable Net Premium source column. "
                'Check the mapping workbook.'
            )

        # Build an index of existing master rows using the three-field duplicate key.
        policy_col = master_index[norm('Policy_No')]
        registration_col = master_index[norm('Final_Registration_No')]
        premium_col = master_index[norm('Net_Premium')]
        duplicate_index = {}
        for row_no in range(2, master_ws.max_row + 1):
            existing = {
                'Policy_No': master_ws.cell(row_no, policy_col).value,
                'Final_Registration_No': master_ws.cell(row_no, registration_col).value,
                'Net_Premium': master_ws.cell(row_no, premium_col).value,
            }
            key = duplicate_key(existing)
            if key:
                duplicate_index[key] = row_no

        next_row = max(master_ws.max_row + 1, 2)
        if not dry_run:
            backup_path = create_backup(master_file)

        for excel_row, values in enumerate(source_ws.iter_rows(min_row=2, values_only=True), start=2):
            try:
                # Keep duplicate source headers distinct by occurrence number.
                source_record = {}
                header_counts = {}
                header_totals = {}
                for header in source_headers:
                    if not blank(header):
                        key = norm(header)
                        header_totals[key] = header_totals.get(key, 0) + 1
                for idx, header in enumerate(source_headers):
                    if blank(header) or idx >= len(values):
                        continue
                    key = norm(header)
                    header_counts[key] = header_counts.get(key, 0) + 1
                    unique_key = f"{header} [{header_counts[key]}]" if header_totals[key] > 1 else header
                    source_record[unique_key] = values[idx]
                record = build_record(source_record, field_mapping, insurer_map['insurer'])
                policy_number = record.get('Policy_No')
                if blank(policy_number):
                    totals['skipped'] += 1
                    log_rows.append([source_file.name, selected_sheet, excel_row, 'SKIPPED', 'Policy number is blank', ''])
                    continue

                key = duplicate_key(record)
                if key is None:
                    totals['skipped'] += 1
                    log_rows.append([source_file.name, selected_sheet, excel_row, 'SKIPPED', 'Unable to form duplicate key', policy_number])
                    continue

                existing_row = duplicate_index.get(key)
                if existing_row and not update_existing_records:
                    totals['skipped'] += 1
                    log_rows.append([source_file.name, selected_sheet, excel_row, 'SKIPPED_DUPLICATE', 'Matching master record exists', policy_number])
                    continue

                action = 'UPDATED' if existing_row else 'CREATED'
                target_row = existing_row if existing_row else next_row
                now = datetime.now().replace(microsecond=0)
                if existing_row:
                    record['Modified Time'] = now
                else:
                    record['Created Time'] = now

                if not dry_run:
                    for field_name, value in record.items():
                        column = master_index.get(norm(field_name))
                        if not column:
                            continue
                        cell = master_ws.cell(target_row, column)
                        cell.value = value
                        if field_name in DATE_FIELDS and isinstance(value, (date, datetime)):
                            cell.number_format = 'dd mmm, yyyy'
                        elif field_name in PREMIUM_FIELDS:
                            cell.number_format = '#,##0.00;[Red]-#,##0.00'

                if existing_row:
                    totals['updated'] += 1
                else:
                    totals['created'] += 1
                    duplicate_index[key] = target_row
                    next_row += 1
                log_rows.append([source_file.name, selected_sheet, excel_row, action, '', policy_number])
            except Exception as exc:
                totals['failed'] += 1
                log_rows.append([source_file.name, selected_sheet, excel_row, 'FAILED', str(exc), ''])
                LOG.exception('Failed processing source row %s', excel_row)

        if not dry_run:
            temp_master = master_file.with_name(
                f'.{master_file.stem}_tmp_{datetime.now():%Y%m%d_%H%M%S_%f}{master_file.suffix}'
            )
            master_wb.save(temp_master)
            temp_master.replace(master_file)

    finally:
        if source_wb is not None:
            source_wb.close()
        if master_wb is not None:
            master_wb.close()
        if temp_converted is not None:
            try:
                temp_converted.unlink(missing_ok=True)
            except Exception:
                LOG.warning('Could not remove temporary converted workbook: %s', temp_converted)

    log_file = master_file.parent / (
        f'POSP_processing_{norm(insurer_name)}_{datetime.now():%Y%m%d_%H%M%S}.csv'
    )
    with log_file.open('w', newline='', encoding='utf-8-sig') as handle:
        writer = csv.writer(handle)
        writer.writerow(['Source File', 'Source Sheet', 'Excel Row', 'Action', 'Details', 'Policy No'])
        writer.writerows(log_rows)

    return {
        'success': totals['failed'] == 0,
        'insurer': insurer_map['insurer'],
        'source_file': str(source_file),
        'source_sheet': selected_sheet,
        'master_file': str(master_file),
        'master_sheet': MASTER_SHEET,
        'dry_run': dry_run,
        'summary': totals,
        'mapping_fields_matched': len(field_mapping),
        'mapping_fields_missing': [f'{target} <- {source}' for target, source in missing_headers],
        'log_file': str(log_file),
        'backup_file': str(backup_path) if backup_path else None,
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description='Process ONE POSP insurer Excel file using the selected insurer mapping.'
    )
    parser.add_argument('--insurer', help='Insurer name exactly as listed in the mapping workbook')
    parser.add_argument('--file', help='Full path to the one source file (.xls, .xlsx or .xlsm)')
    parser.add_argument('--mapping-file', default=str(MAPPING_FILE), help='Mapping workbook path')
    parser.add_argument('--master-file', default=str(MASTER_FILE), help='Master workbook path')
    parser.add_argument('--source-sheet', help='Optional source worksheet name; default is first sheet')
    parser.add_argument('--dry-run', action='store_true', help='Test without changing the master workbook')
    parser.add_argument('--no-update-existing', action='store_true', help='Skip duplicates instead of updating them')
    parser.add_argument('--list-insurers', action='store_true', help='List insurer names from the mapping workbook')
    args = parser.parse_args()

    if args.list_insurers:
        for insurer in get_available_insurers(args.mapping_file):
            print(insurer)
        return 0

    if not args.insurer or not args.file:
        parser.error('Both --insurer and --file are required. Only the specified file is processed.')

    result = process_uploaded_file(
        uploaded_file_path=args.file,
        insurer_name=args.insurer,
        mapping_file_path=args.mapping_file,
        master_file_path=args.master_file,
        dry_run=args.dry_run,
        update_existing_records=not args.no_update_existing,
        source_sheet_name=args.source_sheet,
    )

    print('\n========== POSP PROCESSING RESULT ==========')
    for key, value in result.items():
        print(f'{key}: {value}')
    print('===========================================')
    return 0 if result['success'] else 2


if __name__ == '__main__':
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s | %(levelname)s | %(message)s',
        stream=sys.stdout,
    )
    try:
        raise SystemExit(main())
    except Exception as exc:
        LOG.exception('Processing stopped: %s', exc)
        raise SystemExit(1)
