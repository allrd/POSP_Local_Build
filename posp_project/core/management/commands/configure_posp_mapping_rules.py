"""
Configure calculated fields in the POSP insurer mapping table.

Default behaviour is DRY RUN. Use --commit to save the two calculation rules.

Usage:
    python manage.py configure_posp_mapping_rules

    python manage.py configure_posp_mapping_rules --commit
"""

from django.core.management.base import BaseCommand, CommandError
from django.db import transaction

from core.models import Insurer, InsurerMapping


CALCULATED_FIELDS = [
    {
        "insurer_name": "POSP-Reliance",
        "master_field": "Net_Premium",
        "source_field": "",
        "calculation_rule": "RELIANCE_NET",
        "required": True,
    },
    {
        "insurer_name": "POSP-HDFC Ergo",
        "master_field": "Addon_Premium",
        "source_field": "",
        "calculation_rule": "HDFC_ADDON",
        "required": False,
    },
]


class Command(BaseCommand):
    help = "Configure Reliance and HDFC Ergo calculated mapping fields."

    def add_arguments(self, parser):
        parser.add_argument(
            "--commit",
            action="store_true",
            help="Save the calculated-field configuration. Without this flag, dry-run only.",
        )

    def handle(self, *args, **options):
        commit_changes = options["commit"]
        operations = []

        for item in CALCULATED_FIELDS:
            try:
                insurer = Insurer.objects.get(name=item["insurer_name"])
            except Insurer.DoesNotExist as exc:
                raise CommandError(
                    f"Insurer not found in core_insurer: {item['insurer_name']}"
                ) from exc

            mapping = InsurerMapping.objects.filter(
                insurer=insurer,
                master_field=item["master_field"],
            ).first()

            action = "CREATE" if mapping is None else "UPDATE"
            current = None
            if mapping is not None:
                current = {
                    "source_field": mapping.source_field,
                    "calculation_rule": mapping.calculation_rule,
                    "required": mapping.required,
                    "active": mapping.active,
                }

            operations.append((insurer, item, action, current))

        self.stdout.write("Calculated mapping configuration:")
        for insurer, item, action, current in operations:
            self.stdout.write(
                f"  {insurer.name} | {item['master_field']} | {action}"
            )
            self.stdout.write(
                f"    target: rule={item['calculation_rule']}, "
                f"source_field={item['source_field']!r}, "
                f"required={item['required']}, active=True"
            )
            if current is not None:
                self.stdout.write(f"    current: {current}")

        if not commit_changes:
            self.stdout.write(
                self.style.WARNING(
                    "DRY RUN ONLY: no database rows were created or modified. "
                    "Use --commit after reviewing the proposed changes."
                )
            )
            return

        with transaction.atomic():
            for insurer, item, action, current in operations:
                InsurerMapping.objects.update_or_create(
                    insurer=insurer,
                    master_field=item["master_field"],
                    defaults={
                        "source_field": item["source_field"],
                        "calculation_rule": item["calculation_rule"],
                        "required": item["required"],
                        "active": True,
                    },
                )

        self.stdout.write(
            self.style.SUCCESS(
                "Configured 2 calculated mapping fields successfully."
            )
        )
