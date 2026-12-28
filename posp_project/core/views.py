from decimal import Decimal

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.paginator import Paginator
from django.db.models import Q
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone
from openpyxl import Workbook

from .models import Insurer, ImportBatch, Policy, PolicyNonpositive


# The two policy models share the same schema. Keep export columns identical,
# but always query and download each table independently.
POLICY_EXPORT_FIELDS = [
    "insurer__name",
    "policy_no",
    "final_registration_no",
    "policy_issue_date",
    "month",
    "product",
    "sub_product",
    "jibl_product",
    "policy_plan",
    "od_premium",
    "tp_premium",
    "cpa_personal_accident",
    "addon_premium",
    "net_premium",
    "gst",
    "gross_premium",
    "make",
    "model",
    "vehicle_type",
    "fuel_type",
    "vehicle_weight_gross",
    "cubic_capacity",
    "rto_location",
    "rto_state",
    "business_type",
    "policy_start_date",
    "policy_expiry_date",
    "insured_name",
    "contact_no",
    "customer_email_id",
    "address",
    "pin_code",
    "sum_assured_idv",
    "vehicle_registration_no",
    "vehicle_engine_no",
    "vehicle_chassis_no",
    "registration_date",
    "rto_code",
    "additional_policy_no",
    "insurer_mis",
    "vehicle_mfg_year",
]

POLICY_EXPORT_HEADERS = [
    "Insurer",
    "Policy_No",
    "Final_Registration_No",
    "Policy_Issue_Date",
    "Month",
    "Product",
    "Sub_product",
    "JIBL_Product",
    "Policy_Plan",
    "OD_Premium",
    "TP_Premium",
    "CPA_Personal_Accident",
    "Addon_Premium",
    "Net_Premium",
    "GST",
    "Gross Premium",
    "Make",
    "Model",
    "Vehicle_Type",
    "Fuel_Type",
    "Vehicle_Weight_Gross",
    "Cubic_Capacity",
    "RTO_Location",
    "RTO_State",
    "Business_Type",
    "Policy_Start_Date",
    "Policy_Expiry_Date",
    "Insured_Name",
    "Contact_No",
    "Customer_Email_ID",
    "Address",
    "Pin_Code",
    "Sum_Assured_IDV",
    "Vehicle_Registration_No",
    "Vehicle_Engine_No",
    "Vehicle_Chassis_No",
    "Registration_Date",
    "RTO_Code",
    "Additional_Policy_No",
    "Insurer mis",
    "Vehicle_Mfg_Year",
]


def _filter_policy_queryset(queryset, query):
    if query:
        queryset = queryset.filter(
            Q(policy_no__icontains=query)
            | Q(final_registration_no__icontains=query)
            | Q(vehicle_registration_no__icontains=query)
            | Q(insured_name__icontains=query)
            | Q(insurer__name__icontains=query)
        )
    return queryset


def _policy_page(request, queryset, template_name, extra_context=None):
    query = request.GET.get("q", "").strip()
    queryset = _filter_policy_queryset(queryset, query)
    paginator = Paginator(queryset, 100)
    page_obj = paginator.get_page(request.GET.get("page"))
    context = {
        "policies": page_obj.object_list,
        "page_obj": page_obj,
        "q": query,
        "count": paginator.count,
    }
    if extra_context:
        context.update(extra_context)
    return render(request, template_name, context)


@login_required
def dashboard(request):
    core_policy_record_count = Policy.objects.count()
    positive_policy_count = Policy.objects.filter(net_premium__gt=0).count()
    core_policy_missing_premium_count = Policy.objects.filter(
        net_premium__isnull=True
    ).count()
    zero_policy_count = PolicyNonpositive.objects.filter(net_premium=0).count()
    negative_policy_count = PolicyNonpositive.objects.filter(net_premium__lt=0).count()
    nonpositive_policy_count = PolicyNonpositive.objects.count()

    return render(
        request,
        "core/dashboard.html",
        {
            "batches": ImportBatch.objects.select_related("insurer").order_by(
                "-created_at"
            )[:10],
            "core_policy_record_count": core_policy_record_count,
            "positive_policy_count": positive_policy_count,
            "core_policy_missing_premium_count": core_policy_missing_premium_count,
            "nonpositive_policy_count": nonpositive_policy_count,
            "zero_policy_count": zero_policy_count,
            "negative_policy_count": negative_policy_count,
            "batch_count": ImportBatch.objects.count(),
        },
    )


@login_required
def new_import(request):
    if request.method == "POST":
        insurer = get_object_or_404(
            Insurer, pk=request.POST.get("insurer"), active=True
        )
        uploaded_file = request.FILES.get("source_file")
        if not uploaded_file:
            messages.error(request, "Please select a file.")
            return redirect("new_import")
        if not uploaded_file.name.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv")):
            messages.error(
                request, "Supported formats: .xlsx, .xlsm, .xls and .csv"
            )
            return redirect("new_import")

        batch = ImportBatch.objects.create(
            insurer=insurer,
            source_file=uploaded_file,
            source_sheet=request.POST.get("source_sheet", ""),
            uploaded_by=request.user,
        )
        messages.success(
            request,
            f"Import batch #{batch.pk} queued. The background worker will process it automatically.",
        )
        return redirect("import_detail", batch_id=batch.pk)

    return render(
        request,
        "core/new_import.html",
        {"insurers": Insurer.objects.filter(active=True).order_by("name")},
    )


@login_required
def import_detail(request, batch_id):
    batch = get_object_or_404(
        ImportBatch.objects.select_related("insurer"), pk=batch_id
    )
    return render(
        request,
        "core/import_detail.html",
        {"batch": batch, "logs": batch.row_logs.all()[:100]},
    )


@login_required
def policy_list(request):
    """Positive-premium policies from core_policy only."""
    rows = Policy.objects.select_related("insurer").order_by("-updated_at", "-pk")
    missing_premium_count = Policy.objects.filter(net_premium__isnull=True).count()
    return _policy_page(
        request,
        rows,
        "core/policy_list.html",
        {"missing_premium_count": missing_premium_count},
    )


@login_required
def nonpositive_policy_list(request):
    """Zero/negative-premium policies from core_policy_nonpositive only."""
    rows = PolicyNonpositive.objects.select_related("insurer").order_by(
        "-updated_at", "-pk"
    )
    zero_count = PolicyNonpositive.objects.filter(net_premium=0).count()
    negative_count = PolicyNonpositive.objects.filter(net_premium__lt=0).count()
    return _policy_page(
        request,
        rows,
        "core/nonpositive_policy_list.html",
        {
            "zero_count": zero_count,
            "negative_count": negative_count,
        },
    )


def _export_policy_table(model, filename_prefix, sheet_title):
    workbook = Workbook(write_only=False)
    worksheet = workbook.active
    worksheet.title = sheet_title
    worksheet.append(POLICY_EXPORT_HEADERS)
    worksheet.freeze_panes = "A2"

    queryset = model.objects.select_related("insurer").order_by("pk")
    for row in queryset.values_list(*POLICY_EXPORT_FIELDS).iterator(chunk_size=2000):
        excel_row = []
        for value in row:
            if isinstance(value, Decimal):
                excel_row.append(float(value))
            elif hasattr(value, "isoformat"):
                excel_row.append(value.isoformat())
            else:
                excel_row.append(value)
        worksheet.append(excel_row)

    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.column_dimensions["A"].width = 24
    worksheet.column_dimensions["B"].width = 24
    worksheet.column_dimensions["C"].width = 22
    worksheet.column_dimensions["D"].width = 18

    response = HttpResponse(
        content_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    )
    response["Content-Disposition"] = (
        f'attachment; filename="{filename_prefix}_{timezone.localdate():%Y%m%d}.xlsx"'
    )
    workbook.save(response)
    return response


@login_required
def export_positive_policies(request):
    """Download only records stored in core_policy."""
    return _export_policy_table(
        Policy, "POSP_Core_Policy_Table", "Core Policy Table"
    )


@login_required
def export_nonpositive_policies(request):
    """Download only records stored in core_policy_nonpositive."""
    return _export_policy_table(
        PolicyNonpositive,
        "POSP_Core_Policy_Nonpositive_Table",
        "Core Policy Nonpositive Table",
    )


@login_required
def export_master(request):
    """Backward-compatible endpoint: the old export URL now exports positive only."""
    if request.method != "POST":
        return redirect("policy_list")
    return export_positive_policies(request)
