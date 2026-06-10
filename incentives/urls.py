from django.urls import path
from . import views

urlpatterns = [
    path("", views.home, name="home"),

    path("bonus/upload/", views.bonus_upload, name="bonus_upload"),
    path("bonus/list/", views.bonus_list, name="bonus_list"),

    path("incentive-due/upload/", views.incentive_due_upload, name="incentive_due_upload"),
    path("incentive-due/list/", views.incentive_due_list, name="incentive_due_list"),

    path("incentive-payment/upload/", views.incentive_payment_upload, name="incentive_payment_upload"),
    path("incentive-payment/list/", views.incentive_payment_list, name="incentive_payment_list"),

    path("upload-repository/", views.upload_repository, name="upload_repository"),
    path(
    "repository/download/<int:pk>/",
    views.download_repository_file,
    name="download_repository_file"),
    path(
    "recon/incentive-due-vs-payment/",
    views.incentive_due_vs_payment_recon,
    name="incentive_due_vs_payment_recon"),
    path(
    "recon/incentive-due-vs-payment/excel/",
    views.incentive_due_vs_payment_excel,
    name="incentive_due_vs_payment_excel"),
    path(
    "recon/employee-incentive-ledger/",
    views.employee_incentive_ledger,
    name="employee_incentive_ledger"),
    path(
    "recon/employee-incentive-ledger/excel/",
    views.employee_incentive_ledger_excel,
    name="employee_incentive_ledger_excel"),
    path(
    "recon/bonus-vs-payment/",
    views.bonus_vs_payment_recon,
    name="bonus_vs_payment_recon"),
    path(
    "recon/bonus-vs-payment/excel/",
    views.bonus_vs_payment_excel,
    name="bonus_vs_payment_excel"),
    path(
    "quarter-expense/upload/",
    views.quarter_expense_upload,
    name="quarter_expense_upload"),
]