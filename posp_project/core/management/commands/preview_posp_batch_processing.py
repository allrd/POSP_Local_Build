"""Read-only preview of POSP batch transformations using PostgreSQL mappings.

This command exercises the same mapping and transformation functions used by
core.posp_engine.process_batch, but does not create/update policies, import
logs, or batch status fields.

Usage:
    python manage.py preview_posp_batch_processing --batch-id 10
    python manage.py preview_posp_batch_processing --batch-id 3 --sample-rows 10
"""

from collections import Counter
from pathlib import Path

from django.core.management.base import BaseCommand, CommandError

from core.models import ImportBatch
from core.posp_engine import (
    _apply_database_calculation_rules,
    _duplicate_key,
    _load_database_mapping,
    _read_source,
    _source_record,
)
import process_posp_policies_updated as legacy


DISPLAY_FIELDS = (
     "Policy_No",
    "Final_Registration_No",
    "Vehicle_Registration_No",
    "Policy_Issue_Date",
    "Policy_Start_Date",
    "Policy_Expiry_Date",
    "Net_Premium",
    "OD_Premium",
    "TP_Premium",
    "Addon_Premium",
    "Gross Premium",
    "GST",
)


def mask_policy_number(value):
    value = legacy.as_text(value) or ""
    if len(value) <= 4:
        return "*" * len(value)
    return "*" * (len(value) - 4) + value[-4:]


class Command(BaseCommand):
    help = "Preview POSP row transformations without changing any database data."

    def add_arguments(self, parser):
        parser.add_argument("--batch-id", type=int, required=True)
        parser.add_argument("--sample-rows", type=int, default=5)

    def handle(self, *args, **options):
        batch_id = options["batch_id"]
        sample_limit = options["sample_rows"]
        if sample_limit < 0:
            raise CommandError("--sample-rows cannot be negative.")

        try:
            batch = ImportBatch.objects.select_related("insurer").get(pk=batch_id)
        except ImportBatch.DoesNotExist as exc:
            raise CommandError(f"Import batch {batch_id} does not exist.") from exc

        if not batch.insurer.active:
            raise CommandError(f"Insurer is inactive: {batch.insurer.name}")

        insurer_map = _load_database_mapping(batch.insurer)
        source_path = Path(batch.source_file.path)
        if not source_path.is_file():
            raise CommandError(f"Source file does not exist: {source_path}")

        headers, rows, close_source = _read_source(source_path, batch.source_sheet)
        master_header_index = {
            legacy.norm(value): value for value in legacy.CANONICAL_FIELDS.values()
        }

        totals = Counter()
        shown_samples = 0
        missing_required_examples = []
        row_errors = []

        try:
            field_mapping, missing_headers = legacy.make_source_mapping(
                insurer_map, headers, master_header_index
            )

            if "policyno" not in field_mapping:
                raise CommandError(
                    "The active database mapping does not resolve Policy_No to "
                    "a source column in this file. No data was changed."
                )

            self.stdout.write(f"Batch ID: {batch.pk}")
            self.stdout.write(f"Insurer: {batch.insurer.name}")
            self.stdout.write(f"Source file: {batch.source_file.name}")
            self.stdout.write(
                f"Direct source fields matched: {len(field_mapping)}"
            )
            self.stdout.write(
                "Calculation rules: "
                + (", ".join(rule["rule"] for rule in insurer_map["calculation_rules"]) or "None")
            )
            self.stdout.write(
                f"Required fields: {', '.join(field for _, field, _ in insurer_map['required_fields']) or 'None'}"
            )

            for row_no, values in rows:
                if not values or all(legacy.blank(value) for value in values):
                    continue

                totals["rows_read"] += 1
                try:
                    source = _source_record(headers, values)
                    record = legacy.build_record(
                        source, field_mapping, insurer_map["insurer"]
                    )
                    _apply_database_calculation_rules(
                        record,
                        insurer_map["calculation_rules"],
                        source_record=source,
                        field_mapping=field_mapping,
                    )

                    missing_required = [
                        field_name
                        for _target, field_name, _rule in insurer_map["required_fields"]
                        if legacy.blank(record.get(field_name))
                    ]

                    policy_no = legacy.policy_norm(record.get("Policy_No"))
                    if not policy_no:
                        totals["blank_policy_no"] += 1
                    elif missing_required:
                        totals["missing_required"] += 1
                        if len(missing_required_examples) < 10:
                            missing_required_examples.append(
                                (row_no, policy_no[-4:], missing_required)
                            )
                    elif not _duplicate_key(record):
                        totals["no_duplicate_key"] += 1
                    else:
                        totals["processable"] += 1

                    if shown_samples < sample_limit:
                        safe_values = []
                        for field in DISPLAY_FIELDS:
                            value = record.get(field)
                            if field == "Policy_No":
                                value = mask_policy_number(value)
                            elif field in {"Final_Registration_No", "Vehicle_Registration_No"}:
                                # Do not print full vehicle registration identifiers.
                                value = mask_policy_number(value)
                            if value is not None and value != "":
                                safe_values.append(f"{field}={value}")
                        self.stdout.write(
                            f"\nSample Excel row {row_no}: "
                            + (" | ".join(safe_values) if safe_values else "No mapped display values")
                        )
                        if missing_required:
                            self.stdout.write(
                                self.style.WARNING(
                                    "  Missing required fields: " + ", ".join(missing_required)
                                )
                            )
                        shown_samples += 1

                except Exception as exc:
                    totals["row_errors"] += 1
                    if len(row_errors) < 10:
                        row_errors.append((row_no, str(exc)))

            self.stdout.write("\nPreview summary:")
            self.stdout.write(f"  Non-empty rows read: {totals['rows_read']}")
            self.stdout.write(f"  Processable rows: {totals['processable']}")
            self.stdout.write(f"  Blank Policy_No: {totals['blank_policy_no']}")
            self.stdout.write(f"  Rows missing required fields: {totals['missing_required']}")
            self.stdout.write(f"  Rows without duplicate key: {totals['no_duplicate_key']}")
            self.stdout.write(f"  Row transformation errors: {totals['row_errors']}")

            if missing_headers:
                self.stdout.write(
                    self.style.WARNING(
                        f"\nConfigured source headers absent from this file: {len(missing_headers)}"
                    )
                )
                for target, source_header in missing_headers[:30]:
                    self.stdout.write(f"  {target} <- {source_header}")
            else:
                self.stdout.write(self.style.SUCCESS("\nAll configured source headers matched."))

            if missing_required_examples:
                self.stdout.write("\nExamples of missing required data:")
                for row_no, policy_suffix, fields in missing_required_examples:
                    self.stdout.write(
                        f"  Excel row {row_no}, policy ending {policy_suffix}: {', '.join(fields)}"
                    )

            if row_errors:
                self.stdout.write("\nExamples of row transformation errors:")
                for row_no, message in row_errors:
                    self.stdout.write(f"  Excel row {row_no}: {message}")

            self.stdout.write(
                self.style.SUCCESS(
                    "\nRead-only preview complete. No policies, import logs, or batch fields were changed."
                )
            )

        finally:
            close_source()
