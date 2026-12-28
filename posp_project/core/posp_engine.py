"""Database-backed POSP import engine.

Insurer header mappings are loaded from core_insurermapping. Positive Net
Premium records are stored in core_policy; zero and negative records are stored
in the schema-replica core_policy_nonpositive table. Existing parsing,
normalisation, premium calculations and duplicate-key logic are retained.
"""
from __future__ import annotations

import csv
import re
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from django.db import connection, transaction

from .models import (
    ImportBatch, ImportRowLog, InsurerMapping, Policy, PolicyNonpositive,
)

# Reuse the tested parsing, field normalisation and insurer-specific business
# transformations from the existing importer.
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

DATE_MODEL_FIELDS = {
    'policy_issue_date',
    'policy_start_date',
    'policy_expiry_date',
    'registration_date',
}
DECIMAL_MODEL_FIELDS = {
    'od_premium',
    'tp_premium',
    'cpa_personal_accident',
    'addon_premium',
    'net_premium',
    'gst',
    'gross_premium',
    'sum_assured_idv',
}

SUPPORTED_CALCULATION_RULES = {
    'DIRECT',
    'RELIANCE_NET',
    'HDFC_ADDON',
}

CALCULATION_RULE_TARGETS = {
    'RELIANCE_NET': 'netpremium',
    'HDFC_ADDON': 'addonpremium',
}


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
        # Some insurer portals export an HTML table but use an .xls extension.
        # Detect the content before attempting binary XLS conversion.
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
                raise ValueError(
                    'The .xls file contains HTML but no readable data table was found.'
                )

            # Ignore portal banner/summary tables and use the largest table.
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
                for row_no, values in enumerate(
                    table.itertuples(index=False, name=None), start=2
                ):
                    yield row_no, values

            return headers, rows(), lambda: None

        temp_path = legacy.convert_xls_to_xlsx(path)
        path = temp_path

    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)

    if sheet_name and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
    elif len(wb.sheetnames) == 1:
        # A single-sheet workbook is unambiguous even if the saved sheet name
        # is outdated.
        ws = wb[wb.sheetnames[0]]
    elif sheet_name:
        available = ', '.join(wb.sheetnames)
        wb.close()
        if temp_path:
            temp_path.unlink(missing_ok=True)
        raise ValueError(
            f"Worksheet '{sheet_name}' not found. Workbook has multiple "
            f"worksheets: {available}. Please specify the correct worksheet."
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
    """Preserve repeated headers as 'Header [1]', 'Header [2]', etc."""
    totals = {}
    counts = {}
    record = {}

    for header in headers:
        if not legacy.blank(header):
            key = legacy.norm(header)
            totals[key] = totals.get(key, 0) + 1

    for index, header in enumerate(headers):
        if legacy.blank(header) or index >= len(values):
            continue

        key = legacy.norm(header)
        counts[key] = counts.get(key, 0) + 1
        unique_key = (
            f'{header} [{counts[key]}]' if totals[key] > 1 else str(header)
        )
        record[unique_key] = values[index]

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

    text_value = legacy.as_text(value)
    return text_value or ''


def _duplicate_key(record):
    """Keep the existing duplicate-key logic unchanged."""
    policy_no = legacy.policy_norm(record.get('Policy_No'))
    if not policy_no:
        return ''

    registration = (
        record.get('Final_Registration_No')
        or record.get('Vehicle_Registration_No')
    )
    premium = legacy.to_decimal(record.get('Net_Premium'))
    rounded_premium = legacy.rounded(premium) if premium is not None else 0
    reg = legacy.reg_norm(registration)

    return f'{policy_no.casefold()}|{reg}|{rounded_premium}'


def _load_database_mapping(insurer):
    """Load active mappings for one insurer from core_insurermapping."""
    mapping_rows = list(
        InsurerMapping.objects.filter(insurer=insurer, active=True)
        .order_by('master_field')
    )

    if not mapping_rows:
        raise ValueError(
            f'No active database mappings found for insurer: {insurer.name}'
        )

    fields = {}
    calculation_rules = []
    required_fields = []
    seen_targets = set()
    insurer_key = legacy.norm(insurer.name)

    for mapping in mapping_rows:
        target_norm = legacy.norm(mapping.master_field)
        if target_norm not in legacy.CANONICAL_FIELDS:
            raise ValueError(
                f"Unsupported master field '{mapping.master_field}' in the "
                f"database mapping for {insurer.name}."
            )

        if target_norm in seen_targets:
            raise ValueError(
                f"Multiple database mappings resolve to the same master field "
                f"'{legacy.CANONICAL_FIELDS[target_norm]}' for {insurer.name}."
            )
        seen_targets.add(target_norm)

        rule = (mapping.calculation_rule or 'DIRECT').strip().upper()
        if rule not in SUPPORTED_CALCULATION_RULES:
            raise ValueError(
                f"Unsupported calculation rule '{rule}' for "
                f"{insurer.name} / {mapping.master_field}."
            )

        expected_target = CALCULATION_RULE_TARGETS.get(rule)
        if expected_target and target_norm != expected_target:
            raise ValueError(
                f"Calculation rule '{rule}' must be configured for "
                f"'{legacy.CANONICAL_FIELDS[expected_target]}', not "
                f"'{mapping.master_field}' ({insurer.name})."
            )

        if rule == 'RELIANCE_NET' and insurer_key != legacy.norm('POSP-Reliance'):
            raise ValueError(
                f"Calculation rule 'RELIANCE_NET' is only supported for "
                f"POSP-Reliance, not {insurer.name}."
            )

        if rule == 'HDFC_ADDON' and insurer_key != legacy.norm('POSP-HDFC Ergo'):
            raise ValueError(
                f"Calculation rule 'HDFC_ADDON' is only supported for "
                f"POSP-HDFC Ergo, not {insurer.name}."
            )

        if mapping.required:
            required_fields.append(
                (target_norm, legacy.CANONICAL_FIELDS[target_norm], rule)
            )

        if rule == 'DIRECT':
            source_field = (mapping.source_field or '').strip()
            if source_field and source_field != '-':
                fields[target_norm] = source_field
        else:
            calculation_rules.append(
                {
                    'target': target_norm,
                    'master_field': legacy.CANONICAL_FIELDS[target_norm],
                    'rule': rule,
                }
            )

    # The current importer requires Policy_No to be sourced from the file.
    if 'policyno' not in fields:
        raise ValueError(
            f"The active database mapping for {insurer.name} must contain a "
            "DIRECT Policy_No source-header mapping."
        )

    # These calculations were already present in the legacy importer. Requiring
    # their DB configuration prevents silent reliance on fixed source headers.
    configured_rules = {item['rule'] for item in calculation_rules}

    if insurer_key == legacy.norm('POSP-Reliance') and 'RELIANCE_NET' not in configured_rules:
        raise ValueError(
            "POSP-Reliance requires Net_Premium to use the RELIANCE_NET "
            "calculation rule. Run configure_posp_mapping_rules --commit."
        )

    if insurer_key == legacy.norm('POSP-HDFC Ergo') and 'HDFC_ADDON' not in configured_rules:
        raise ValueError(
            "POSP-HDFC Ergo requires Addon_Premium to use the HDFC_ADDON "
            "calculation rule. Run configure_posp_mapping_rules --commit."
        )

    return {
        'insurer': insurer.name,
        'fields': fields,
        'calculation_rules': calculation_rules,
        'required_fields': required_fields,
    }


def _apply_database_calculation_rules(
    record,
    calculation_rules,
    source_record=None,
    field_mapping=None,
):
    """Apply database-configured calculations using the selected source columns."""
    source_record = source_record or {}
    field_mapping = field_mapping or {}

    def raw_mapped_value(target_norm, canonical_field):
        source_header = field_mapping.get(target_norm)
        if source_header is not None:
            return source_record.get(source_header)
        return record.get(canonical_field)

    for item in calculation_rules:
        rule = item['rule']

        if rule == 'RELIANCE_NET':
            # Use original source precision for the calculation. build_record()
            # rounds the canonical premium fields for storage, but the existing
            # Reliance formula calculates from source values before rounding.
            od = legacy.to_decimal(
                raw_mapped_value('odpremium', 'OD_Premium')
            )
            tp = legacy.to_decimal(
                raw_mapped_value('tppremium', 'TP_Premium')
            )
            addon = legacy.to_decimal(
                raw_mapped_value('addonpremium', 'Addon_Premium')
            )

            if od is not None and tp is not None and addon is not None:
                net_premium = od + tp - addon
                record['Net_Premium'] = legacy.rounded(net_premium)
                # The existing importer derives GST and Gross Premium at 18%
                # after calculating Reliance Net Premium.
                record['GST'] = legacy.rounded(net_premium * Decimal('0.18'))
                record['Gross Premium'] = legacy.rounded(
                    net_premium + (net_premium * Decimal('0.18'))
                )
            else:
                record['Net_Premium'] = None
                record['GST'] = None
                record['Gross Premium'] = None

        elif rule == 'HDFC_ADDON':
            od = legacy.to_decimal(record.get('OD_Premium'))
            tp = legacy.to_decimal(record.get('TP_Premium'))

            # Retain the existing HDFC behaviour: missing inputs yield zero.
            record['Addon_Premium'] = (
                legacy.rounded(od - tp)
                if od is not None and tp is not None
                else 0
            )


def process_batch(batch_id: int):
    """Process one import batch using mappings stored in PostgreSQL."""
    batch = ImportBatch.objects.select_related('insurer').get(pk=batch_id)

    if not batch.insurer.active:
        raise ValueError(f'Insurer is inactive: {batch.insurer.name}')

    insurer_map = _load_database_mapping(batch.insurer)

    source_path = Path(batch.source_file.path)
    headers, rows, close_source = _read_source(source_path, batch.source_sheet)

    master_header_index = {
        legacy.norm(value): value
        for value in legacy.CANONICAL_FIELDS.values()
    }

    totals = {
        'total': 0,
        'created': 0,
        'updated': 0,
        'skipped': 0,
        'failed': 0,
    }

    try:
        field_mapping, missing_headers = legacy.make_source_mapping(
            insurer_map,
            headers,
            master_header_index,
        )

        if 'policyno' not in field_mapping:
            raise ValueError(
                'The active database mapping does not resolve Policy_No to '
                'a source column in the uploaded file.'
            )

        if not field_mapping:
            raise ValueError(
                'No configured insurer source columns matched the uploaded '
                'file headers.'
            )

        for row_no, values in rows:
            if not values or all(legacy.blank(value) for value in values):
                continue

            totals['total'] += 1

            try:
                source_record = _source_record(headers, values)

                # Keep the existing insurer-specific standardisation and
                # calculations (BAGIC, HDFC, Reliance, Magma, FG, Zurich Kotak,
                # Chola and SBI) in the tested legacy function.
                record = legacy.build_record(
                    source_record,
                    field_mapping,
                    insurer_map['insurer'],
                )

                # Apply calculations explicitly configured in PostgreSQL.
                # This makes Reliance/HDFC calculations use the mapped fields,
                # not hard-coded source-header names.
                _apply_database_calculation_rules(
                    record,
                    insurer_map['calculation_rules'],
                    source_record=source_record,
                    field_mapping=field_mapping,
                )

                policy_no = legacy.policy_norm(record.get('Policy_No'))
                if not policy_no:
                    totals['skipped'] += 1
                    ImportRowLog.objects.create(
                        batch=batch,
                        source_row=row_no,
                        status='SKIPPED',
                        message='Policy number is blank',
                    )
                    continue

                # Enforce every required field configured in PostgreSQL.
                # The preview command already checks these fields; processing
                # must apply the same rule so rows with (for example) a missing
                # calculated Reliance Net_Premium are not saved with a zero-
                # premium duplicate key.
                missing_required = [
                    field_name
                    for _target, field_name, _rule in insurer_map['required_fields']
                    if legacy.blank(record.get(field_name))
                ]
                if missing_required:
                    totals['skipped'] += 1
                    ImportRowLog.objects.create(
                        batch=batch,
                        source_row=row_no,
                        status='SKIPPED',
                        policy_no=policy_no,
                        message=(
                            'Missing required field(s): '
                            + ', '.join(missing_required)
                        ),
                    )
                    continue

                # A missing or unparsable Net Premium cannot be classified as
                # positive, zero or negative. Keep it out of both policy tables.
                net_premium = legacy.to_decimal(record.get('Net_Premium'))
                if net_premium is None:
                    totals['failed'] += 1
                    ImportRowLog.objects.create(
                        batch=batch,
                        source_row=row_no,
                        status='FAILED',
                        policy_no=policy_no,
                        message=(
                            'Net_Premium is missing or invalid; record was not '
                            'saved to either policy table.'
                        ),
                    )
                    continue

                key = _duplicate_key(record)
                if not key:
                    totals['skipped'] += 1
                    ImportRowLog.objects.create(
                        batch=batch,
                        source_row=row_no,
                        status='SKIPPED',
                        policy_no=policy_no,
                        message='Unable to form duplicate key',
                    )
                    continue

                # Route positive premiums to the existing policy table and
                # zero/negative premiums to its schema replica.
                if net_premium > 0:
                    target_model = Policy
                    other_model = PolicyNonpositive
                    target_table = 'core_policy'
                    other_table = 'core_policy_nonpositive'
                else:
                    target_model = PolicyNonpositive
                    other_model = Policy
                    target_table = 'core_policy_nonpositive'
                    other_table = 'core_policy'

                values_to_save = {}
                for source_field, model_field in FIELD_TO_MODEL.items():
                    if source_field in record:
                        values_to_save[model_field] = _clean_value(
                            model_field,
                            record[source_field],
                        )

                values_to_save['insurer'] = batch.insurer
                values_to_save['duplicate_key'] = key
                values_to_save['last_import'] = batch

                with transaction.atomic():
                    # The two policy tables have independent unique constraints.
                    # PostgreSQL advisory locking makes the cross-table lookup
                    # safe if more than one worker processes the same key.
                    if connection.vendor == 'postgresql':
                        with connection.cursor() as cursor:
                            cursor.execute(
                                'SELECT pg_advisory_xact_lock(hashtext(%s)::bigint)',
                                [key],
                            )

                    existing_target = (
                        target_model.objects.select_for_update()
                        .filter(duplicate_key=key)
                        .first()
                    )
                    existing_other = (
                        other_model.objects.select_for_update()
                        .filter(duplicate_key=key)
                        .first()
                    )

                    # A key in both tables indicates a pre-existing routing
                    # inconsistency. Stop for this row instead of silently
                    # deleting or overwriting either copy.
                    if existing_target and existing_other:
                        raise ValueError(
                            f'Duplicate key exists in both {target_table} and '
                            f'{other_table}; manual reconciliation is required.'
                        )

                    if existing_target:
                        for field, value in values_to_save.items():
                            setattr(existing_target, field, value)
                        existing_target.save()
                        totals['updated'] += 1
                        status = 'UPDATED'
                        log_message = ''

                    elif existing_other:
                        # The exact same legacy duplicate key exists in the
                        # opposite table. Move it atomically so the key remains
                        # in only one table.
                        #
                        # Do not search by policy number alone when the key
                        # differs: the legacy key includes registration and
                        # rounded Net Premium, and separate premium amounts can
                        # represent genuine adjustment/reversal transactions.
                        target_model.objects.create(**values_to_save)
                        existing_other.delete()
                        totals['updated'] += 1
                        status = 'UPDATED'
                        log_message = (
                            f'Moved matching record from {other_table} to '
                            f'{target_table} based on Net_Premium.'
                        )

                    else:
                        target_model.objects.create(**values_to_save)
                        totals['created'] += 1
                        status = 'CREATED'
                        log_message = ''

                ImportRowLog.objects.create(
                    batch=batch,
                    source_row=row_no,
                    status=status,
                    policy_no=policy_no,
                    message=log_message,
                )

            except Exception as exc:
                totals['failed'] += 1
                ImportRowLog.objects.create(
                    batch=batch,
                    source_row=row_no,
                    status='FAILED',
                    policy_no=str(values[0])[:150] if values else '',
                    message=str(exc)[:4000],
                )

    finally:
        close_source()

    batch.total_rows = totals['total']
    batch.created_count = totals['created']
    batch.updated_count = totals['updated']
    batch.skipped_count = totals['skipped']
    batch.failed_count = totals['failed']
    batch.status = (
        'COMPLETED_ERRORS'
        if totals['failed'] or totals['skipped']
        else 'COMPLETED'
    )

    if missing_headers:
        batch.error_summary = (
            'Some configured source headers were not found: '
            + '; '.join(
                f'{target} <- {source_header}'
                for target, source_header in missing_headers[:20]
            )
        )
    elif totals['failed']:
        batch.error_summary = (
            f"{totals['failed']} row(s) failed. Review row logs for details."
        )
    else:
        batch.error_summary = ''

    batch.finished_at = datetime.now().astimezone()
    batch.save(
        update_fields=[
            'total_rows',
            'created_count',
            'updated_count',
            'skipped_count',
            'failed_count',
            'status',
            'error_summary',
            'finished_at',
        ]
    )

    return totals
