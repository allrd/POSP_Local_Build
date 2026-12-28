from django.core.management.base import BaseCommand, CommandError
from django.db import transaction
from core.models import ImportBatch

class Command(BaseCommand):
    help = 'Requeue a failed POSP import batch for another processing attempt.'

    def add_arguments(self, parser):
        parser.add_argument('batch_id', type=int)

    def handle(self, *args, **options):
        batch_id = options['batch_id']
        with transaction.atomic():
            try:
                batch = ImportBatch.objects.select_for_update().get(pk=batch_id)
            except ImportBatch.DoesNotExist:
                raise CommandError(f'Batch #{batch_id} does not exist.')
            if batch.status == 'PROCESSING':
                raise CommandError('Batch is currently processing; refusing to requeue it.')
            if batch.status not in ('FAILED', 'COMPLETED_ERRORS', 'COMPLETED'):
                raise CommandError(f'Batch status is {batch.status}; only finished batches can be requeued.')
            batch.row_logs.all().delete()
            batch.status = 'QUEUED'
            batch.total_rows = 0
            batch.created_count = 0
            batch.updated_count = 0
            batch.skipped_count = 0
            batch.failed_count = 0
            batch.error_summary = ''
            batch.finished_at = None
            batch.save(update_fields=['status','total_rows','created_count','updated_count','skipped_count','failed_count','error_summary','finished_at'])
        self.stdout.write(self.style.SUCCESS(f'Batch #{batch_id} has been queued again. Start the worker to process it.'))
