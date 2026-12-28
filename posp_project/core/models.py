from django.conf import settings
from django.db import models


class Insurer(models.Model):
    name = models.CharField(max_length=150, unique=True)
    active = models.BooleanField(default=True)

    def __str__(self):
        return self.name


class InsurerMapping(models.Model):
    insurer = models.ForeignKey(
        Insurer,
        on_delete=models.CASCADE,
        related_name="mappings",
    )
    master_field = models.CharField(max_length=100)
    source_field = models.CharField(max_length=150, blank=True)
    calculation_rule = models.CharField(max_length=60, default="DIRECT")
    required = models.BooleanField(default=False)
    active = models.BooleanField(default=True)

    class Meta:
        constraints = [
            models.UniqueConstraint(
                fields=["insurer", "master_field"],
                name="uq_insurer_master_field",
            )
        ]

    def __str__(self):
        return f"{self.insurer} | {self.master_field}"


class ImportBatch(models.Model):
    STATUS = [
        ("QUEUED", "Queued"),
        ("PROCESSING", "Processing"),
        ("COMPLETED", "Completed"),
        ("COMPLETED_ERRORS", "Completed with errors"),
        ("FAILED", "Failed"),
    ]

    insurer = models.ForeignKey(Insurer, on_delete=models.PROTECT)
    source_file = models.FileField(upload_to="imports/%Y/%m/")
    source_sheet = models.CharField(max_length=120, blank=True)
    status = models.CharField(max_length=24, choices=STATUS, default="QUEUED")
    total_rows = models.PositiveIntegerField(default=0)
    created_count = models.PositiveIntegerField(default=0)
    updated_count = models.PositiveIntegerField(default=0)
    skipped_count = models.PositiveIntegerField(default=0)
    failed_count = models.PositiveIntegerField(default=0)
    error_summary = models.TextField(blank=True)
    uploaded_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.PROTECT,
    )
    created_at = models.DateTimeField(auto_now_add=True)
    finished_at = models.DateTimeField(null=True, blank=True)

    def __str__(self):
        return f"{self.insurer} / Batch {self.pk}"


class Policy(models.Model):
    insurer = models.ForeignKey(Insurer, on_delete=models.PROTECT)
    policy_no = models.CharField(max_length=150)
    final_registration_no = models.CharField(max_length=80, blank=True)
    policy_issue_date = models.DateField(null=True, blank=True)
    month = models.CharField(max_length=30, blank=True)
    product = models.CharField(max_length=150, blank=True)
    sub_product = models.CharField(max_length=150, blank=True)
    jibl_product = models.CharField(max_length=150, blank=True)
    policy_plan = models.CharField(max_length=150, blank=True)
    od_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    tp_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    cpa_personal_accident = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    addon_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    net_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    gst = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    gross_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    make = models.CharField(max_length=120, blank=True)
    model = models.CharField(max_length=120, blank=True)
    vehicle_type = models.CharField(max_length=120, blank=True)
    fuel_type = models.CharField(max_length=80, blank=True)
    vehicle_weight_gross = models.CharField(max_length=80, blank=True)
    cubic_capacity = models.CharField(max_length=80, blank=True)
    rto_location = models.CharField(max_length=120, blank=True)
    rto_state = models.CharField(max_length=120, blank=True)
    business_type = models.CharField(max_length=100, blank=True)
    policy_start_date = models.DateField(null=True, blank=True)
    policy_expiry_date = models.DateField(null=True, blank=True)
    insured_name = models.CharField(max_length=200, blank=True)
    contact_no = models.CharField(max_length=50, blank=True)
    customer_email_id = models.EmailField(blank=True)
    address = models.TextField(blank=True)
    pin_code = models.CharField(max_length=20, blank=True)
    sum_assured_idv = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    vehicle_registration_no = models.CharField(max_length=80, blank=True)
    vehicle_engine_no = models.CharField(max_length=120, blank=True)
    vehicle_chassis_no = models.CharField(max_length=120, blank=True)
    registration_date = models.DateField(null=True, blank=True)
    rto_code = models.CharField(max_length=50, blank=True)
    additional_policy_no = models.CharField(max_length=150, blank=True)
    insurer_mis = models.CharField(max_length=150, blank=True)
    vehicle_mfg_year = models.CharField(max_length=20, blank=True)
    duplicate_key = models.CharField(max_length=300, unique=True)
    last_import = models.ForeignKey(
        ImportBatch,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        indexes = [
            models.Index(fields=["policy_no"]),
            models.Index(fields=["final_registration_no"]),
            models.Index(fields=["insurer"]),
        ]

    def __str__(self):
        return self.policy_no


class PolicyNonpositive(models.Model):
    """
    Exact policy-field replica for records whose Net Premium is zero or negative.

    Table name is explicitly set so PostgreSQL creates core_policy_nonpositive.
    Reverse relation names differ only to avoid Django relation-name clashes.
    """

    insurer = models.ForeignKey(
        Insurer,
        on_delete=models.PROTECT,
        related_name="nonpositive_policies",
    )
    policy_no = models.CharField(max_length=150)
    final_registration_no = models.CharField(max_length=80, blank=True)
    policy_issue_date = models.DateField(null=True, blank=True)
    month = models.CharField(max_length=30, blank=True)
    product = models.CharField(max_length=150, blank=True)
    sub_product = models.CharField(max_length=150, blank=True)
    jibl_product = models.CharField(max_length=150, blank=True)
    policy_plan = models.CharField(max_length=150, blank=True)
    od_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    tp_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    cpa_personal_accident = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    addon_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    net_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    gst = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    gross_premium = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    make = models.CharField(max_length=120, blank=True)
    model = models.CharField(max_length=120, blank=True)
    vehicle_type = models.CharField(max_length=120, blank=True)
    fuel_type = models.CharField(max_length=80, blank=True)
    vehicle_weight_gross = models.CharField(max_length=80, blank=True)
    cubic_capacity = models.CharField(max_length=80, blank=True)
    rto_location = models.CharField(max_length=120, blank=True)
    rto_state = models.CharField(max_length=120, blank=True)
    business_type = models.CharField(max_length=100, blank=True)
    policy_start_date = models.DateField(null=True, blank=True)
    policy_expiry_date = models.DateField(null=True, blank=True)
    insured_name = models.CharField(max_length=200, blank=True)
    contact_no = models.CharField(max_length=50, blank=True)
    customer_email_id = models.EmailField(blank=True)
    address = models.TextField(blank=True)
    pin_code = models.CharField(max_length=20, blank=True)
    sum_assured_idv = models.DecimalField(max_digits=16, decimal_places=2, null=True, blank=True)
    vehicle_registration_no = models.CharField(max_length=80, blank=True)
    vehicle_engine_no = models.CharField(max_length=120, blank=True)
    vehicle_chassis_no = models.CharField(max_length=120, blank=True)
    registration_date = models.DateField(null=True, blank=True)
    rto_code = models.CharField(max_length=50, blank=True)
    additional_policy_no = models.CharField(max_length=150, blank=True)
    insurer_mis = models.CharField(max_length=150, blank=True)
    vehicle_mfg_year = models.CharField(max_length=20, blank=True)
    duplicate_key = models.CharField(max_length=300, unique=True)
    last_import = models.ForeignKey(
        ImportBatch,
        null=True,
        blank=True,
        on_delete=models.SET_NULL,
        related_name="nonpositive_policies",
    )
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        db_table = "core_policy_nonpositive"
        indexes = [
            models.Index(fields=["policy_no"]),
            models.Index(fields=["final_registration_no"]),
            models.Index(fields=["insurer"]),
        ]

    def __str__(self):
        return self.policy_no


class ImportRowLog(models.Model):
    batch = models.ForeignKey(
        ImportBatch,
        on_delete=models.CASCADE,
        related_name="row_logs",
    )
    source_row = models.PositiveIntegerField()
    status = models.CharField(max_length=20)
    policy_no = models.CharField(max_length=150, blank=True)
    message = models.TextField(blank=True)
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        ordering = ["source_row"]
