from django.contrib import admin

from .models import (
    Insurer,
    InsurerMapping,
    ImportBatch,
    Policy,
    PolicyNonpositive,
    ImportRowLog,
)


# =========================================================
# INSURER MAPPING INLINE
# =========================================================

class MappingInline(admin.TabularInline):
    model = InsurerMapping
    extra = 0
    fields = (
        "master_field",
        "source_field",
        "calculation_rule",
        "required",
        "active",
    )


# =========================================================
# INSURER ADMIN
# =========================================================

@admin.register(Insurer)
class InsurerAdmin(admin.ModelAdmin):

    list_display = (
        "id",
        "name",
        "active",
    )

    search_fields = ("name",)
    list_filter = ("active",)

    inlines = [MappingInline]


# =========================================================
# IMPORT BATCH ADMIN
# =========================================================

@admin.register(ImportBatch)
class ImportBatchAdmin(admin.ModelAdmin):

    list_display = (
        "id",
        "insurer",
        "status",
        "total_rows",
        "created_count",
        "updated_count",
        "skipped_count",
        "failed_count",
        "created_at",
        "finished_at",
    )

    search_fields = (
        "insurer__name",
        "source_file",
    )

    list_filter = (
        "insurer",
        "status",
    )

    readonly_fields = (
        "created_at",
        "finished_at",
    )

    list_select_related = ("insurer",)
    date_hierarchy = "created_at"
    ordering = ("-created_at",)
    list_per_page = 50


# =========================================================
# COMMON POLICY ADMIN CONFIGURATION
# =========================================================

class BasePolicyAdmin(admin.ModelAdmin):

    list_display = (
        "id",
        "policy_no",
        "insurer",
        "final_registration_no",
        "insured_name",
        "vehicle_registration_no",
        "make",
        "model",
        "product",
        "policy_issue_date",
        "policy_start_date",
        "policy_expiry_date",
        "od_premium",
        "tp_premium",
        "addon_premium",
        "net_premium",
        "gst",
        "gross_premium",
        "created_at",
    )

    search_fields = (
        "policy_no",
        "final_registration_no",
        "vehicle_registration_no",
        "insured_name",
        "vehicle_engine_no",
        "vehicle_chassis_no",
        "insurer__name",
    )

    list_filter = (
        "insurer",
        "product",
        "policy_start_date",
        "policy_expiry_date",
    )

    list_select_related = (
        "insurer",
        "last_import",
    )

    ordering = ("-created_at",)
    date_hierarchy = "created_at"
    list_per_page = 50
    list_display_links = ("policy_no",)


# =========================================================
# POSITIVE POLICY ADMIN
# Database table: core_policy
# =========================================================

@admin.register(Policy)
class PolicyAdmin(BasePolicyAdmin):
    pass


# =========================================================
# ZERO / NEGATIVE POLICY ADMIN
# Database table: core_policy_nonpositive
# =========================================================

@admin.register(PolicyNonpositive)
class PolicyNonpositiveAdmin(BasePolicyAdmin):
    pass


# =========================================================
# IMPORT ROW LOG ADMIN
# =========================================================

@admin.register(ImportRowLog)
class ImportRowLogAdmin(admin.ModelAdmin):

    list_display = (
        "id",
        "batch",
        "source_row",
        "status",
        "policy_no",
        "message",
        "created_at",
    )

    search_fields = (
        "policy_no",
        "message",
        "batch__id",
    )

    list_filter = (
        "status",
        "batch",
    )

    list_select_related = ("batch",)
    readonly_fields = ("created_at",)
    ordering = ("-created_at",)
    list_per_page = 100


# =========================================================
# INSURER MAPPING ADMIN
# Database table: core_insurermapping
# =========================================================

@admin.register(InsurerMapping)
class InsurerMappingAdmin(admin.ModelAdmin):

    list_display = (
        "id",
        "insurer",
        "master_field",
        "source_field",
        "calculation_rule",
        "required",
        "active",
    )

    search_fields = (
        "insurer__name",
        "master_field",
        "source_field",
    )

    list_filter = (
        "insurer",
        "calculation_rule",
        "required",
        "active",
    )

    list_editable = (
        "source_field",
        "calculation_rule",
        "required",
        "active",
    )

    list_select_related = ("insurer",)
    ordering = ("insurer__name", "master_field")
    list_per_page = 50