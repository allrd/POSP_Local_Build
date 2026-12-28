"""
Import the wide POSP mapping CSV into core_insurermapping.

Default behaviour is DRY RUN. No rows are written unless --commit is supplied.

Usage from the project root:
    python manage.py import_posp_mapping_csv \
        --file POSP_Mapping_Fields_2026_12_28_headers_normalized.csv

Actual insert:
    python manage.py import_posp_mapping_csv \
        --file POSP_Mapping_Fields_2026_12_28_headers_normalized.csv \
        --commit
"""

import csv
from pathlib import Path

from django.core.management.base import BaseCommand, CommandError
from django.db import connection, transaction


METADATA_COLUMNS = {
    "Record_Id",
    "Insurance_Company",
    "POSP_Mapping_Fields_Owner.id",
    "POSP_Mapping_Fields_Owner",
    "Created_Time",
    "Modified_Time",
    "Last_Activity_Time",
    "Tag",
    "Unsubscribed_Mode",
    "Unsubscribed_Time",
    "Locked",
    "Change_Log_Time",
}

# These columns are importer/configuration values, not source-header mappings.
NON_MAPPING_COLUMNS = {
    "YTC_Folder_ID",
    "Completed_Folder_ID",
    "Start_At",
}

# Align the CSV field labels with the canonical names used by the POSP engine.
MASTER_FIELD_ALIASES = {
    "Vehicle_Weight_(Gross)": "Vehicle_Weight_Gross",
    "Sum_Assured/IDV": "Sum_Assured_IDV",
    "CPA_(Personal_Accident)": "CPA_Personal_Accident",
}


class Command(BaseCommand):
    help = "Dry-run or import the POSP insurer mapping CSV into PostgreSQL."

    def add_arguments(self, parser):
        parser.add_argument(
            "--file",
            required=True,
            help="Path to the normalized POSP mapping CSV.",
        )
        parser.add_argument(
            "--commit",
            action="store_true",
            help="Write new mappings. Without this flag, the command is dry-run only.",
        )

    def handle(self, *args, **options):
        csv_path = Path(options["file"]).expanduser().resolve()
        commit_changes = options["commit"]

        if not csv_path.is_file():
            raise CommandError(f"Mapping CSV not found: {csv_path}")

        if connection.vendor != "postgresql":
            raise CommandError(
                "This command expects PostgreSQL because it uses "
                "PostgreSQL ON CONFLICT syntax."
            )

        records, csv_insurers, skipped_placeholders = self.read_mapping_csv(csv_path)

        self.stdout.write(f"CSV file: {csv_path}")
        self.stdout.write(f"Insurers in CSV: {len(csv_insurers)}")
        self.stdout.write(f"Direct mapping rows in CSV: {len(records)}")
        self.stdout.write(
            f"Skipped blank/'-' mapping cells: {skipped_placeholders}"
        )

        with connection.cursor() as cursor:
            cursor.execute("SELECT id, name FROM core_insurer ORDER BY name")
            db_insurers = {name: insurer_id for insurer_id, name in cursor.fetchall()}

            missing_insurers = sorted(set(csv_insurers) - set(db_insurers))
            if missing_insurers:
                raise CommandError(
                    "These insurer names from the CSV do not exist in core_insurer: "
                    + ", ".join(missing_insurers)
                )

            cursor.execute(
                """
                SELECT insurer_id, master_field, source_field,
                       calculation_rule, required, active
                FROM core_insurermapping
                """
            )
            existing_rows = cursor.fetchall()

        existing = {
            (insurer_id, master_field): {
                "source_field": source_field,
                "calculation_rule": calculation_rule,
                "required": required,
                "active": active,
            }
            for (
                insurer_id,
                master_field,
                source_field,
                calculation_rule,
                required,
                active,
            ) in existing_rows
        }

        new_records = []
        identical_existing = 0
        conflicts = []

        for record in records:
            insurer_id = db_insurers[record["insurer_name"]]
            key = (insurer_id, record["master_field"])
            previous = existing.get(key)

            if previous is None:
                new_records.append((insurer_id, record))
                continue

            same = (
                previous["source_field"] == record["source_field"]
                and previous["calculation_rule"] == "DIRECT"
                and previous["required"] == record["required"]
                and previous["active"] is True
            )
            if same:
                identical_existing += 1
            else:
                conflicts.append(
                    (
                        record["insurer_name"],
                        record["master_field"],
                        previous["source_field"],
                        record["source_field"],
                    )
                )

        if conflicts:
            self.stdout.write(self.style.ERROR("Existing mapping conflicts found:"))
            for insurer, field, old_source, new_source in conflicts[:30]:
                self.stdout.write(
                    f"  {insurer} | {field}: database={old_source!r}, CSV={new_source!r}"
                )
            raise CommandError(
                f"{len(conflicts)} existing mapping(s) differ from the CSV. "
                "Nothing was changed. Review these conflicts before importing."
            )

        self.stdout.write(f"Already imported and identical: {identical_existing}")
        self.stdout.write(f"New mappings available to insert: {len(new_records)}")

        if not commit_changes:
            self.stdout.write(
                self.style.WARNING(
                    "DRY RUN ONLY: database was not modified. "
                    "Use --commit only after reviewing these counts."
                )
            )
            return

        insert_sql = """
            INSERT INTO core_insurermapping
                (insurer_id, master_field, source_field,
                 calculation_rule, required, active)
            VALUES (%s, %s, %s, %s, %s, %s)
            ON CONFLICT (insurer_id, master_field) DO NOTHING
        """

        inserted = 0
        with transaction.atomic():
            with connection.cursor() as cursor:
                for insurer_id, record in new_records:
                    cursor.execute(
                        insert_sql,
                        [
                            insurer_id,
                            record["master_field"],
                            record["source_field"],
                            "DIRECT",
                            record["required"],
                            True,
                        ],
                    )
                    inserted += cursor.rowcount

        self.stdout.write(self.style.SUCCESS(f"Inserted mappings: {inserted}"))
        self.stdout.write(
            "Import finished. Existing records were not overwritten."
        )

    def read_mapping_csv(self, csv_path):
        with csv_path.open("r", newline="", encoding="utf-8-sig") as handle:
            reader = csv.DictReader(handle)

            if not reader.fieldnames:
                raise CommandError("The CSV is empty or has no header row.")

            required_columns = {"Insurance_Company", "Policy_No"}
            missing = required_columns - set(reader.fieldnames)
            if missing:
                raise CommandError(
                    "Required CSV column(s) missing: " + ", ".join(sorted(missing))
                )

            mapping_columns = [
                column
                for column in reader.fieldnames
                if column not in METADATA_COLUMNS | NON_MAPPING_COLUMNS
            ]

            if not mapping_columns:
                raise CommandError("No mapping columns were found in the CSV.")

            records = []
            insurers = set()
            seen_pairs = set()
            skipped = 0

            for row_number, row in enumerate(reader, start=2):
                insurer_name = (row.get("Insurance_Company") or "").strip()
                if not insurer_name:
                    raise CommandError(
                        f"CSV row {row_number} has a blank Insurance_Company."
                    )

                insurers.add(insurer_name)

                for csv_master_field in mapping_columns:
                    source_field = row.get(csv_master_field) or ""

                    # Preserve source-header text as supplied in the mapping CSV.
                    # Strip is used only to recognise empty values and '-'.
                    if not source_field.strip() or source_field.strip() == "-":
                        skipped += 1
                        continue

                    master_field = MASTER_FIELD_ALIASES.get(
                        csv_master_field, csv_master_field
                    )
                    pair = (insurer_name, master_field)

                    if pair in seen_pairs:
                        raise CommandError(
                            f"Duplicate insurer/master field in CSV: "
                            f"{insurer_name} / {master_field}"
                        )
                    seen_pairs.add(pair)

                    records.append(
                        {
                            "insurer_name": insurer_name,
                            "master_field": master_field,
                            "source_field": source_field,
                            # Policy_No is the mandatory field checked by the
                            # current POSP processing engine. Other required
                            # flags need business confirmation.
                            "required": master_field == "Policy_No",
                        }
                    )

        return records, insurers, skipped
