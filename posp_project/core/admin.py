from django.contrib import admin
from .models import Insurer,InsurerMapping,ImportBatch,Policy,ImportRowLog
class MappingInline(admin.TabularInline): model=InsurerMapping; extra=0
@admin.register(Insurer)
class InsurerAdmin(admin.ModelAdmin): list_display=('name','active'); inlines=[MappingInline]
@admin.register(ImportBatch)
class ImportBatchAdmin(admin.ModelAdmin): list_display=('id','insurer','status','total_rows','created_count','updated_count','failed_count','created_at'); readonly_fields=('created_at','finished_at')
@admin.register(Policy)
class PolicyAdmin(admin.ModelAdmin): list_display=('policy_no','insurer','final_registration_no','net_premium','policy_start_date','policy_expiry_date'); search_fields=('policy_no','final_registration_no','insured_name')
admin.site.register(ImportRowLog)
