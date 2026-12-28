"""Database-backed POSP import engine using the existing insurer mapping rules."""
from __future__ import annotations

import csv
import re
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from django.db import transaction

from .models import ImportBatch, ImportRowLog, Policy

# Reuse the tested insurer mapping and premium rules from the legacy importer.
# This module is shipped beside the Django project at the repository root.
import process_posp_policies_updated as legacy

FIELD_TO_MODEL = {
    'Policy_No': 'policy_no',
    'Final_Registration_No': 'final_registration_no',
    'Policy_Issue_Date': 'policy_issue_date',
    'Month': 'month',
    'Product': 'product',
    'Sub_product': 'sub_product',
    'JIBL_Product': 'jibl_product',
    'Policy_Plan': 'policy_plan',
    'OD_Premium': 'od_premium',
    'TP_Premium': 'tp_premium',
    'CPA_Personal_Accident': 'cpa_personal_accident',
    'Addon_Premium': 'addon_premium',
    'Net_Premium': 'net_premium',
    'GST': 'gst',
    'Gross Premium': 'gross_premium',
    'Make': 'make',
    'Model': 'model',
    'Vehicle_Type': 'vehicle_type',
    'Fuel_Type': 'fuel_type',
    'Vehicle_Weight_Gross': 'vehicle_weight_gross',
    'Cubic_Capacity': 'cubic_capacity',
    'RTO_Location': 'rto_location',
    'RTO_State': 'rto_state',
    'Business_Type': 'business_type',
    'Policy_Start_Date': 'policy_start_date',
    'Policy_Expiry_Date': 'policy_expiry_date',
    'Insured_Name': 'insured_name',
    'Contact_No': 'contact_no',
    'Customer_Email_ID': 'customer_email_id',
    'Address': 'address',
    'Pin_Code': 'pin_code',
    'Sum_Assured_IDV': 'sum_assured_idv',
    'Vehicle_Registration_No': 'vehicle_registration_no',
    'Vehicle_Engine_No': 'vehicle_engine_no',
    'Vehicle_Chassis_No': 'vehicle_chassis_no',
    'Registration_Date': 'registration_date',
    'RTO_Code': 'rto_code',
    'Additional_Policy_No': 'additional_policy_no',
    'Insurer mis': 'insurer_mis',
    'Vehicle_Mfg_Year': 'vehicle_mfg_year',
}
DATE_MODEL_FIELDS = {'policy_issue_date', 'policy_start_date', 'policy_expiry_date', 'registration_date'}
DECIMAL_MODEL_FIELDS = {
    'od_premium', 'tp_premium', 'cpa_personal_accident', 'addon_premium',
    'net_premium', 'gst', 'gross_premium', 'sum_assured_idv',
}


def _mapping_workbook_path() -> Path:
    # Root project file is stable in local development and can later be moved to S3.
    return Path(__file__).resolve().parents[2] / 'POSP_Mapping_Fields_Master_Aligned_BAGIC_Updated.xlsx'


def _read_source(path: Path, sheet_name: str):
    """Return (headers, iterator of (Excel-like row number, values), close callback)."""
    suffix = path.suffix.lower()
    if suffix == '.csv':
        handle = path.open('r', newline='', encoding='utf-8-sig')
        sample = handle.read(4096)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample) if sample.strip() else csv.excel
        except csv.Error:
            dialect = csv.excel
        reader = csv.reader(handle, dialect)
        headers = next(reader, [])
        def rows():
            for row_no, values in enumerate(reader, start=2):
                yield row_no, values
        return headers, rows(), handle.close

    temp_path = None
    if suffix == '.xls':
        # Some insurer portals export an HTML table but name the download
        # with an .xls extension. Detect that content before sending it to
        # the binary XLS converter.
        with path.open('rb') as source_file:
            signature = source_file.read(4096).lstrip(b'\xef\xbb\xbf\x00\t\r\n ')
        is_html_table = (
            signature.startswith((b'<', b'<!DOCTYPE', b'<?xml'))
            or (b'<table' in signature.lower() and b'<html' in signature.lower())
        )
        if is_html_table:
            try:
                import pandas as pd
            except ImportError as exc:
                raise RuntimeError(
                    'HTML-based XLS import requires pandas and lxml. '
                    'Run: pip install -r requirements.txt'
                ) from exc

            tables = pd.read_html(path, flavor='lxml', keep_default_na=False)
            if not tables:
                raise ValueError('The .xls file contains HTML but no readable data table was found.')
            # Choose the largest table so portal banners/summary tables do not
            # get mistaken for the policy data. Re-read it with string
            # converters to preserve policy numbers and registration values.
            table_index = max(
                range(len(tables)),
                key=lambda index: tables[index].shape[0] * tables[index].shape[1],
            )
            column_count = len(tables[table_index].columns)
            table = pd.read_html(
                path,
                flavor='lxml',
                keep_default_na=False,
                converters={index: str for index in range(column_count)},
            )[table_index]
            headers = list(table.columns)
            def rows():
                for row_no, values in enumerate(table.itertuples(index=False, name=None), start=2):
                    yield row_no, values
            return headers, rows(), lambda: None

        temp_path = legacy.convert_xls_to_xlsx(path)
        path = temp_path
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    elif len(wb.sheetnames) == 1:
        # A single-sheet workbook is unambiguous. Use its only worksheet even
        # when an outdated/incorrect sheet name was saved with the batch.
        ws = wb[wb.sheetnames[0]]
    elif sheet_name:
        available = ', '.join(wb.sheetnames)
        wb.close()
        if temp_path:
            temp_path.unlink(missing_ok=True)
        raise ValueError(
            f"Worksheet '{sheet_name}' not found. Workbook has multiple worksheets: {available}. "
            "Please specify the correct worksheet name when uploading."
        )
    else:
        ws = wb[wb.sheetnames[0]]
    iterator = ws.iter_rows(values_only=True)
    headers = list(next(iterator, []))
    def rows():
        for row_no, values in enumerate(iterator, start=2):
            yield row_no, values
    def close():
        wb.close()
        if temp_path:
            temp_path.unlink(missing_ok=True)
    return headers, rows(), close


def _source_record(headers, values):
    totals, counts, record = {}, {}, {}
    for header in headers:
        if not legacy.blank(header):
            key = legacy.norm(header)
            totals[key] = totals.get(key, 0) + 1
    for index, header in enumerate(headers):
        if legacy.blank(header) or index >= len(values):
            continue
        key = legacy.norm(header)
        counts[key] = counts.get(key, 0) + 1
        unique = f'{header} [{counts[key]}]' if totals[key] > 1 else str(header)
        record[unique] = values[index]
    return record


def _clean_value(field, value):
    if value is None:
        return None if field in DATE_MODEL_FIELDS | DECIMAL_MODEL_FIELDS else ''
    if field in DATE_MODEL_FIELDS:
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        return legacy.parse_date(value)
    if field in DECIMAL_MODEL_FIELDS:
        number = legacy.to_decimal(value)
        return number.quantize(Decimal('0.01')) if number is not None else None
    text = legacy.as_text(value)
    return text or ''


def _duplicate_key(record):
    policy_no = legacy.policy_norm(record.get('Policy_No'))
    if not policy_no:
        return ''
    registration = record.get('Final_Registration_No') or record.get('Vehicle_Registration_No')
    premium = legacy.to_decimal(record.get('Net_Premium'))
    rounded_premium = legacy.rounded(premium) if premium is not None else 0
    reg = legacy.reg_norm(registration)
    return f'{policy_no.casefold()}|{reg}|{rounded_premium}'


def process_batch(batch_id: int):
    """Process one batch. Each row is committed with its audit log."""
    batch = ImportBatch.objects.select_related('insurer').get(pk=batch_id)
    mapping_path = _mapping_workbook_path()
    if not mapping_path.is_file():
        raise FileNotFoundError(f'Insurer mapping workbook not found: {mapping_path}')

    mappings = legacy.load_insurer_mappings(mapping_path)
    insurer_map = legacy.select_insurer_mapping(batch.insurer.name, mappings)
    source_path = Path(batch.source_file.path)
    headers, rows, close_source = _read_source(source_path, batch.source_sheet)
    master_header_index = {legacy.norm(value): value for value in legacy.CANONICAL_FIELDS.values()}
    field_mapping, missing_headers = legacy.make_source_mapping(insurer_map, headers, master_header_index)
    required = {'policyno'}
    if not any(k in field_mapping for k in required):
        close_source()
        raise ValueError('The insurer mapping does not contain a usable Policy_No source column.')
    if not field_mapping:
        close_source()
        raise ValueError('No configured insurer columns matched the uploaded file headers.')

    totals = {'total': 0, 'created': 0, 'updated': 0, 'skipped': 0, 'failed': 0}
    try:
        for row_no, values in rows:
            if not values or all(legacy.blank(v) for v in values):
                continue
            totals['total'] += 1
            try:
                source_record = _source_record(headers, values)
                record = legacy.build_record(source_record, field_mapping, insurer_map['insurer'])
                policy_no = legacy.policy_norm(record.get('Policy_No'))
                if not policy_no:
                    totals['skipped'] += 1
                    ImportRowLog.objects.create(batch=batch, source_row=row_no, status='SKIPPED', message='Policy number is blank')
                    continue
                key = _duplicate_key(record)
                if not key:
                    totals['skipped'] += 1
                    ImportRowLog.objects.create(batch=batch, source_row=row_no, status='SKIPPED', policy_no=policy_no, message='Unable to form duplicate key')
                    continue

                values_to_save = {}
                for source_field, model_field in FIELD_TO_MODEL.items():
                    if source_field in record:
                        values_to_save[model_field] = _clean_value(model_field, record[source_field])
                values_to_save['insurer'] = batch.insurer
                values_to_save['duplicate_key'] = key
                values_to_save['last_import'] = batch

                with transaction.atomic():
                    existing = Policy.objects.select_for_update().filter(duplicate_key=key).first()
                    if existing:
                        for field, value in values_to_save.items():
                            setattr(existing, field, value)
                        existing.save()
                        totals['updated'] += 1
                        status = 'UPDATED'
                    else:
                        Policy.objects.create(**values_to_save)
                        totals['created'] += 1
                        status = 'CREATED'
                ImportRowLog.objects.create(batch=batch, source_row=row_no, status=status, policy_no=policy_no)
            except Exception as exc:
                totals['failed'] += 1
                ImportRowLog.objects.create(batch=batch, source_row=row_no, status='FAILED', policy_no=str(values[0])[:150] if values else '', message=str(exc)[:4000])
    finally:
        close_source()

    batch.total_rows = totals['total']
    batch.created_count = totals['created']
    batch.updated_count = totals['updated']
    batch.skipped_count = totals['skipped']
    batch.failed_count = totals['failed']
    batch.status = 'COMPLETED_ERRORS' if totals['failed'] or totals['skipped'] else 'COMPLETED'
    if missing_headers:
        batch.error_summary = 'Some configured source headers were not found: ' + '; '.join(f'{a} <- {b}' for a, b in missing_headers[:20])
    elif totals['failed']:
        batch.error_summary = f"{totals['failed']} row(s) failed. Review row logs for details."
    batch.finished_at = datetime.now().astimezone()
    batch.save(update_fields=['total_rows','created_count','updated_count','skipped_count','failed_count','status','error_summary','finished_at'])
    return totals
