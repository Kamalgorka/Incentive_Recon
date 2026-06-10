from django.contrib import admin

from .models import (
    UploadRepository,
    BonusDue,
    IncentiveDue,
    IncentivePayment,
)


@admin.register(UploadRepository)
class UploadRepositoryAdmin(admin.ModelAdmin):
    list_display = (
        "upload_year",
        "upload_month",
        "upload_type",
        "file_name",
        "total_records",
        "uploaded_at",
    )
    list_filter = ("upload_year", "upload_month", "upload_type")
    search_fields = ("file_name",)


@admin.register(BonusDue)
class BonusDueAdmin(admin.ModelAdmin):
    list_display = (
        "month",
        "employee_code",
        "employee_name",
        "amount",
        "uploaded_at",
    )
    list_filter = ("month",)
    search_fields = ("employee_code", "employee_name")


@admin.register(IncentiveDue)
class IncentiveDueAdmin(admin.ModelAdmin):
    list_display = (
        "month",
        "employee_code",
        "employee_name",
        "fuel",
        "incentive",
        "weekly",
        "cpp",
        "arrear_free",
        "total_due",
        "uploaded_at",
    )
    list_filter = ("month",)
    search_fields = ("employee_code", "employee_name")


@admin.register(IncentivePayment)
class IncentivePaymentAdmin(admin.ModelAdmin):
    list_display = (
        "due_month",
        "payment_date",
        "payment_month",
        "employee_code",
        "employee_name",
        "fuel",
        "incentive",
        "weekly",
        "cpp",
        "arrear_free",
        "total_payment",
        "uploaded_at",
    )
    list_filter = ("due_month", "payment_month")
    search_fields = ("employee_code", "employee_name")