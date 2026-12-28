import csv
from datetime import datetime
from decimal import Decimal
from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.db.models import Q
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from django.utils import timezone
from openpyxl import Workbook
from .models import Insurer, ImportBatch, Policy


@login_required
def dashboard(request):
    return render(
        request,
        "core/dashboard.html",
        {
            "batches": ImportBatch.objects.select_related("insurer").order_by(
                "-created_at"
            )[:10],
            "policy_count": Policy.objects.count(),
            "batch_count": ImportBatch.objects.count(),
        },
    )


@login_required
def new_import(request):
    if request.method == "POST":
        insurer = get_object_or_404(
            Insurer, pk=request.POST.get("insurer"), active=True
        )
        f = request.FILES.get("source_file")
        if not f:
            messages.error(request, "Please select a file.")
            return redirect("new_import")
        if not f.name.lower().endswith((".xlsx", ".xlsm", ".xls", ".csv")):
            messages.error(request, "Supported formats: .xlsx, .xlsm, .xls and .csv")
            return redirect("new_import")
        batch = ImportBatch.objects.create(
            insurer=insurer,
            source_file=f,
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
    q = request.GET.get("q", "").strip()
    rows = Policy.objects.select_related("insurer").order_by("-updated_at")
    if q:
        rows = rows.filter(
            Q(policy_no__icontains=q)
            | Q(final_registration_no__icontains=q)
            | Q(insured_name__icontains=q)
        )
    return render(
        request,
        "core/policy_list.html",
        {"policies": rows[:300], "q": q, "count": rows.count()},
    )


@login_required
def export_master(request):
    if request.method != "POST":
        return redirect("dashboard")
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    fields = [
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
    headers = [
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
    ws.append(headers)
    for row in (
        Policy.objects.select_related("insurer")
        .values_list(*fields)
        .iterator(chunk_size=2000)
    ):
        ws.append(
            [
                (
                    v.isoformat()
                    if hasattr(v, "isoformat")
                    else (float(v) if isinstance(v, Decimal) else v)
                )
                for v in row
            ]
        )
    response = HttpResponse(
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    response["Content-Disposition"] = (
        f'attachment; filename="POSP_Master_{timezone.localdate():%Y%m%d}.xlsx"'
    )
    wb.save(response)
    return response
