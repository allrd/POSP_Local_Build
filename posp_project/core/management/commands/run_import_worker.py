import time
import traceback
from django.core.management.base import BaseCommand
from django.db import close_old_connections, transaction
from django.utils import timezone
from core.models import ImportBatch
from core.posp_engine import process_batch

class Command(BaseCommand):
    help = 'Continuously process queued POSP import batches.'

    def add_arguments(self, parser):
        parser.add_argument('--poll-seconds', type=float, default=3.0)
        parser.add_argument('--once', action='store_true', help='Process at most one queued batch and exit.')

    def handle(self, *args, **options):
        poll = max(0.5, options['poll_seconds'])
        self.stdout.write(self.style.SUCCESS('POSP import worker started. Waiting for queued batches...'))
        while True:
            close_old_connections()
            batch_id = None
            with transaction.atomic():
                batch = ImportBatch.objects.select_for_update(skip_locked=True).filter(status='QUEUED').order_by('created_at').first()
                if batch:
                    batch.status = 'PROCESSING'
                    batch.save(update_fields=['status'])
                    batch_id = batch.pk
            if batch_id is not None:
                self.stdout.write(f'Processing batch #{batch_id}...')
                try:
                    totals = process_batch(batch_id)
                    self.stdout.write(self.style.SUCCESS(f'Batch #{batch_id} finished: {totals}'))
                except Exception as exc:
                    ImportBatch.objects.filter(pk=batch_id).update(
                        status='FAILED', error_summary=f'{exc}\n{traceback.format_exc()[:6000]}', finished_at=timezone.now()
                    )
                    self.stderr.write(self.style.ERROR(f'Batch #{batch_id} failed: {exc}'))
                if options['once']:
                    return
            else:
                if options['once']:
                    self.stdout.write('No queued batches found.')
                    return
                time.sleep(poll)
