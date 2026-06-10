from openpyxl import Workbook
from django.http import HttpResponse
import os
import pandas as pd
from decimal import Decimal
from django.conf import settings
from django.shortcuts import render, redirect
from django.contrib import messages
from django.utils import timezone
from django.db.models import Sum, Q
from django.http import FileResponse, Http404
from .models import UploadRepository, BonusDue, IncentiveDue, IncentivePayment, QuarterExpenseBooking


BONUS_COLUMNS = [
    "Month",
    "Employee Code",
    "Name of Employee",
    "Amount",
]

INCENTIVE_DUE_COLUMNS = [
    "Month",
    "Employee Code",
    "Name of Employee",
    "Fuel",
    "Incentive",
    "Weekly",
    "CPP",
    "Arrear Free",
]

PAYMENT_COLUMNS = [
    "Due Month",
    "Payment Date",
    "Employee Code",
    "Name of Employee",
    "Fuel",
    "Incentive",
    "Weekly",
    "CPP",
    "Arrear Free",
]

QUARTER_EXPENSE_COLUMNS = [
    "Financial Year",
    "Quarter",
    "Employee Code",
    "Name of Employee",
    "Exp. Booked",
    "Remarks",
]


# =========================================================
# COMMON HELPERS
# =========================================================

def clean_amount(value):
    try:
        if pd.isna(value) or value == "":
            return Decimal("0.00")
        return Decimal(str(value).replace(",", "").strip())
    except Exception:
        return Decimal("0.00")


def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()
def clean_employee_code(value):
    if pd.isna(value):
        return ""

    try:
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
    except Exception:
        pass

    text = str(value).strip()

    if text.endswith(".0"):
        text = text[:-2]

    return text

def normalize_month(value):
    if pd.isna(value):
        return ""

    try:
        dt = pd.to_datetime(value)
        return dt.strftime("%Y-%m")
    except Exception:
        value = str(value).strip()
        if len(value) >= 7:
            return value[:7]
        return value


def normalize_payment_date(value):
    if pd.isna(value):
        return None

    try:
        dt = pd.to_datetime(value, dayfirst=True)
        return dt.date()
    except Exception:
        return None


def calc_pending(due, paid):
    pending_due = Decimal("0.00")
    pending_payment = Decimal("0.00")

    if due > paid:
        pending_payment = due - paid
    elif paid > due:
        pending_due = paid - due

    return pending_due, pending_payment


def save_uploaded_file(excel_file, upload_month, upload_type):
    upload_year = upload_month[:4]
    month_folder = upload_month[5:7]

    timestamp = timezone.now().strftime("%Y%m%d_%H%M%S")
    safe_name = excel_file.name.replace(" ", "_")

    folder = os.path.join(
        settings.BASE_DIR,
        "upload_repository",
        upload_year,
        month_folder,
        upload_type,
    )

    os.makedirs(folder, exist_ok=True)

    file_path = os.path.join(folder, f"{timestamp}_{safe_name}")

    with open(file_path, "wb+") as destination:
        for chunk in excel_file.chunks():
            destination.write(chunk)

    return file_path


# =========================================================
# HOME
# =========================================================

def home(request):
    return render(request, "incentives/home.html")


# =========================================================
# BONUS UPLOAD / LIST
# =========================================================

def bonus_upload(request):
    if request.method == "POST":
        excel_file = request.FILES.get("excel_file")

        if not excel_file:
            messages.error(request, "Please upload Bonus Excel file.")
            return redirect("bonus_upload")

        try:
            df = pd.read_excel(excel_file)
            df.columns = df.columns.astype(str).str.strip()

            missing = [col for col in BONUS_COLUMNS if col not in df.columns]
            if missing:
                messages.error(request, "Missing columns: " + ", ".join(missing))
                return redirect("bonus_upload")

            df["Month"] = df["Month"].apply(normalize_month)
            df = df[df["Employee Code"].notna()]
            df = df[df["Month"] != ""]

            upload_month = df["Month"].dropna().astype(str).iloc[0]
            file_path = save_uploaded_file(excel_file, upload_month, "Bonus")

            repo = UploadRepository.objects.create(
                upload_year=upload_month[:4],
                upload_month=upload_month,
                upload_type="BONUS",
                file_name=excel_file.name,
                file_path=file_path,
                total_records=len(df),
            )

            for _, row in df.iterrows():
                month = normalize_month(row["Month"])
                employee_code = clean_text(row["Employee Code"])

                if not employee_code:
                    continue

                BonusDue.objects.update_or_create(
                    month=month,
                    employee_code=employee_code,
                    defaults={
                        "upload_repo": repo,
                        "employee_name": clean_text(row["Name of Employee"]),
                        "amount": clean_amount(row["Amount"]),
                    },
                )

            messages.success(request, "Bonus data uploaded successfully.")
            return redirect("bonus_list")

        except Exception as e:
            messages.error(request, f"Upload failed: {str(e)}")
            return redirect("bonus_upload")

    return render(request, "incentives/bonus_upload.html")


def bonus_list(request):
    selected_month = request.GET.get("month", "")
    data = BonusDue.objects.all().order_by("-uploaded_at")

    if selected_month:
        data = data.filter(month=selected_month)

    return render(request, "incentives/bonus_list.html", {
        "data": data,
        "selected_month": selected_month,
    })


# =========================================================
# INCENTIVE DUE UPLOAD / LIST
# =========================================================

def incentive_due_upload(request):
    if request.method == "POST":
        excel_file = request.FILES.get("excel_file")

        if not excel_file:
            messages.error(request, "Please upload Incentive Due Excel file.")
            return redirect("incentive_due_upload")

        try:
            df = pd.read_excel(excel_file)
            df.columns = df.columns.astype(str).str.strip()

            missing = [col for col in INCENTIVE_DUE_COLUMNS if col not in df.columns]
            if missing:
                messages.error(request, "Missing columns: " + ", ".join(missing))
                return redirect("incentive_due_upload")

            df["Month"] = df["Month"].apply(normalize_month)
            df = df[df["Employee Code"].notna()]
            df = df[df["Month"] != ""]

            upload_month = df["Month"].dropna().astype(str).iloc[0]
            file_path = save_uploaded_file(excel_file, upload_month, "Incentive_Due")

            repo = UploadRepository.objects.create(
                upload_year=upload_month[:4],
                upload_month=upload_month,
                upload_type="INCENTIVE_DUE",
                file_name=excel_file.name,
                file_path=file_path,
                total_records=len(df),
            )

            for _, row in df.iterrows():
                month = normalize_month(row["Month"])
                employee_code = clean_text(row["Employee Code"])

                if not employee_code:
                    continue

                fuel = clean_amount(row["Fuel"])
                incentive = clean_amount(row["Incentive"])
                weekly = clean_amount(row["Weekly"])
                cpp = clean_amount(row["CPP"])
                arrear_free = clean_amount(row["Arrear Free"])

                IncentiveDue.objects.update_or_create(
                    month=month,
                    employee_code=employee_code,
                    defaults={
                        "upload_repo": repo,
                        "employee_name": clean_text(row["Name of Employee"]),
                        "fuel": fuel,
                        "incentive": incentive,
                        "weekly": weekly,
                        "cpp": cpp,
                        "arrear_free": arrear_free,
                        "total_due": fuel + incentive + weekly + cpp + arrear_free,
                    },
                )

            messages.success(request, "Incentive Due data uploaded successfully.")
            return redirect("incentive_due_list")

        except Exception as e:
            messages.error(request, f"Upload failed: {str(e)}")
            return redirect("incentive_due_upload")

    return render(request, "incentives/incentive_due_upload.html")


def incentive_due_list(request):
    selected_month = request.GET.get("month", "")
    data = IncentiveDue.objects.all().order_by("-uploaded_at")

    if selected_month:
        data = data.filter(month=selected_month)

    return render(request, "incentives/incentive_due_list.html", {
        "data": data,
        "selected_month": selected_month,
    })


# =========================================================
# INCENTIVE PAYMENT UPLOAD / LIST
# =========================================================

def incentive_payment_upload(request):
    if request.method == "POST":
        excel_file = request.FILES.get("excel_file")

        if not excel_file:
            messages.error(request, "Please upload Incentive Payment Excel file.")
            return redirect("incentive_payment_upload")

        try:
            df = pd.read_excel(excel_file)
            df.columns = df.columns.astype(str).str.strip()

            missing = [col for col in PAYMENT_COLUMNS if col not in df.columns]
            if missing:
                messages.error(request, "Missing columns: " + ", ".join(missing))
                return redirect("incentive_payment_upload")

            df["Due Month"] = df["Due Month"].apply(normalize_month)
            df["Payment Date"] = df["Payment Date"].apply(normalize_payment_date)

            df = df[df["Employee Code"].notna()]
            df = df[df["Due Month"] != ""]
            df = df[df["Payment Date"].notna()]

            if df.empty:
                messages.error(request, "No valid rows found. Please check Due Month, Payment Date and Employee Code.")
                return redirect("incentive_payment_upload")

            first_payment_date = df["Payment Date"].dropna().iloc[0]
            upload_month = first_payment_date.strftime("%Y-%m")

            file_path = save_uploaded_file(excel_file, upload_month, "Incentive_Payment")

            repo = UploadRepository.objects.create(
                upload_year=upload_month[:4],
                upload_month=upload_month,
                upload_type="INCENTIVE_PAYMENT",
                file_name=excel_file.name,
                file_path=file_path,
                total_records=len(df),
            )

            for _, row in df.iterrows():
                due_month = normalize_month(row["Due Month"])
                payment_date = row["Payment Date"]

                if payment_date is None:
                    continue

                payment_month = payment_date.strftime("%Y-%m")
                employee_code = clean_text(row["Employee Code"])

                if not employee_code:
                    continue

                fuel = clean_amount(row["Fuel"])
                incentive = clean_amount(row["Incentive"])
                weekly = clean_amount(row["Weekly"])
                cpp = clean_amount(row["CPP"])
                arrear_free = clean_amount(row["Arrear Free"])

                IncentivePayment.objects.create(
                    upload_repo=repo,
                    month=due_month,
                    due_month=due_month,
                    payment_date=payment_date,
                    payment_month=payment_month,
                    employee_code=employee_code,
                    employee_name=clean_text(row["Name of Employee"]),
                    fuel=fuel,
                    incentive=incentive,
                    weekly=weekly,
                    cpp=cpp,
                    arrear_free=arrear_free,
                    total_payment=fuel + incentive + weekly + cpp + arrear_free,
                )

            messages.success(request, "Incentive Payment data uploaded successfully.")
            return redirect("incentive_payment_list")

        except Exception as e:
            messages.error(request, f"Upload failed: {str(e)}")
            return redirect("incentive_payment_upload")

    return render(request, "incentives/incentive_payment_upload.html")


def incentive_payment_list(request):
    selected_month = request.GET.get("month", "")

    data = IncentivePayment.objects.values(
        "due_month",
        "payment_month",
        "employee_code",
        "employee_name",
    ).annotate(
        fuel=Sum("fuel"),
        incentive=Sum("incentive"),
        weekly=Sum("weekly"),
        cpp=Sum("cpp"),
        arrear_free=Sum("arrear_free"),
        total_payment=Sum("total_payment"),
    ).order_by("due_month", "payment_month", "employee_code")

    if selected_month:
        data = data.filter(due_month=selected_month)

    return render(request, "incentives/incentive_payment_list.html", {
        "data": data,
        "selected_month": selected_month,
    })


# =========================================================
# UPLOAD REPOSITORY
# =========================================================

def upload_repository(request):
    selected_year = request.GET.get("year", "")
    selected_month = request.GET.get("month", "")
    selected_type = request.GET.get("upload_type", "")

    data = UploadRepository.objects.all().order_by("-uploaded_at")

    if selected_year:
        data = data.filter(upload_year=selected_year)

    if selected_month:
        data = data.filter(upload_month=selected_month)

    if selected_type:
        data = data.filter(upload_type=selected_type)

    return render(request, "incentives/upload_repository.html", {
        "data": data,
        "selected_year": selected_year,
        "selected_month": selected_month,
        "selected_type": selected_type,
    })


def download_repository_file(request, pk):
    try:
        file_obj = UploadRepository.objects.get(id=pk)

        if not file_obj.file_path or not os.path.exists(file_obj.file_path):
            raise Http404("File not found.")

        return FileResponse(
            open(file_obj.file_path, "rb"),
            as_attachment=True,
            filename=os.path.basename(file_obj.file_path)
        )

    except UploadRepository.DoesNotExist:
        raise Http404("Repository file not found.")


# =========================================================
# INCENTIVE DUE VS PAYMENT RECONCILIATION
# Existing report logic kept same.
# =========================================================

def incentive_due_vs_payment_recon(request):
    selected_month = request.GET.get("month", "")
    as_on_month = request.GET.get("as_on", "")
    report_type = request.GET.get("report_type", "summary")

    recon_data = build_incentive_recon_data(selected_month, as_on_month)

    return render(request, "incentives/incentive_due_vs_payment_recon.html", {
        "recon_data": recon_data,
        "selected_month": selected_month,
        "as_on_month": as_on_month,
        "report_type": report_type,
    })


def build_incentive_recon_data(selected_month="", as_on_month=""):
    recon_data = []

    dues_qs = IncentiveDue.objects.all()
    payments_qs = IncentivePayment.objects.all()

    if selected_month:
        dues_qs = dues_qs.filter(month=selected_month)
        payments_qs = payments_qs.filter(due_month=selected_month)

    if as_on_month:
        dues_qs = dues_qs.filter(month__lte=as_on_month)
        payments_qs = payments_qs.filter(payment_month__lte=as_on_month)

    due_keys = set(
        dues_qs.values_list("month", "employee_code")
    )

    payment_keys = set(
        payments_qs.values_list("due_month", "employee_code")
    )

    all_keys = sorted(due_keys.union(payment_keys))

    for month, employee_code in all_keys:
        due_data = dues_qs.filter(
            month=month,
            employee_code=employee_code
        ).aggregate(
            due_fuel=Sum("fuel"),
            due_incentive=Sum("incentive"),
            due_weekly=Sum("weekly"),
            due_cpp=Sum("cpp"),
            due_arrear_free=Sum("arrear_free"),
            total_due=Sum("total_due"),
        )

        payment_data = payments_qs.filter(
            due_month=month,
            employee_code=employee_code
        ).aggregate(
            paid_fuel=Sum("fuel"),
            paid_incentive=Sum("incentive"),
            paid_weekly=Sum("weekly"),
            paid_cpp=Sum("cpp"),
            paid_arrear_free=Sum("arrear_free"),
            total_payment=Sum("total_payment"),
        )

        due_obj = dues_qs.filter(
            month=month,
            employee_code=employee_code
        ).first()

        payment_obj = payments_qs.filter(
            due_month=month,
            employee_code=employee_code
        ).first()

        employee_name = ""
        if due_obj:
            employee_name = due_obj.employee_name
        elif payment_obj:
            employee_name = payment_obj.employee_name

        due_fuel = due_data["due_fuel"] or Decimal("0.00")
        due_incentive = due_data["due_incentive"] or Decimal("0.00")
        due_weekly = due_data["due_weekly"] or Decimal("0.00")
        due_cpp = due_data["due_cpp"] or Decimal("0.00")
        due_arrear_free = due_data["due_arrear_free"] or Decimal("0.00")
        total_due = due_data["total_due"] or Decimal("0.00")

        paid_fuel = payment_data["paid_fuel"] or Decimal("0.00")
        paid_incentive = payment_data["paid_incentive"] or Decimal("0.00")
        paid_weekly = payment_data["paid_weekly"] or Decimal("0.00")
        paid_cpp = payment_data["paid_cpp"] or Decimal("0.00")
        paid_arrear_free = payment_data["paid_arrear_free"] or Decimal("0.00")
        total_payment = payment_data["total_payment"] or Decimal("0.00")

        fuel_pending_due, fuel_pending_payment = calc_pending(due_fuel, paid_fuel)
        incentive_pending_due, incentive_pending_payment = calc_pending(due_incentive, paid_incentive)
        weekly_pending_due, weekly_pending_payment = calc_pending(due_weekly, paid_weekly)
        cpp_pending_due, cpp_pending_payment = calc_pending(due_cpp, paid_cpp)
        arrear_pending_due, arrear_pending_payment = calc_pending(due_arrear_free, paid_arrear_free)
        total_pending_due, total_pending_payment = calc_pending(total_due, total_payment)

        recon_data.append({
            "month": month,
            "employee_code": employee_code,
            "employee_name": employee_name,

            "due_fuel": due_fuel,
            "paid_fuel": paid_fuel,
            "fuel_pending_due": fuel_pending_due,
            "fuel_pending_payment": fuel_pending_payment,

            "due_incentive": due_incentive,
            "paid_incentive": paid_incentive,
            "incentive_pending_due": incentive_pending_due,
            "incentive_pending_payment": incentive_pending_payment,

            "due_weekly": due_weekly,
            "paid_weekly": paid_weekly,
            "weekly_pending_due": weekly_pending_due,
            "weekly_pending_payment": weekly_pending_payment,

            "due_cpp": due_cpp,
            "paid_cpp": paid_cpp,
            "cpp_pending_due": cpp_pending_due,
            "cpp_pending_payment": cpp_pending_payment,

            "due_arrear_free": due_arrear_free,
            "paid_arrear_free": paid_arrear_free,
            "arrear_pending_due": arrear_pending_due,
            "arrear_pending_payment": arrear_pending_payment,

            "total_due": total_due,
            "total_payment": total_payment,
            "total_pending_due": total_pending_due,
            "total_pending_payment": total_pending_payment,
        })

    return recon_data

def incentive_due_vs_payment_excel(request):
    selected_month = request.GET.get("month", "")
    as_on_month = request.GET.get("as_on", "")
    report_type = request.GET.get("report_type", "summary")

    data = build_incentive_recon_data(selected_month, as_on_month)

    wb = Workbook()
    ws = wb.active
    ws.title = "Incentive Recon"

    if report_type == "detail":
        headers = [
            "Month", "Employee Code", "Name of Employee",

            "Due Fuel", "Paid Fuel", "Fuel Pending Due", "Fuel Pending Payment",
            "Due Incentive", "Paid Incentive", "Incentive Pending Due", "Incentive Pending Payment",
            "Due Weekly", "Paid Weekly", "Weekly Pending Due", "Weekly Pending Payment",
            "Due CPP", "Paid CPP", "CPP Pending Due", "CPP Pending Payment",
            "Due Arrear Free", "Paid Arrear Free", "Arrear Free Pending Due", "Arrear Free Pending Payment",

            "Total Due", "Total Payment", "Total Pending Due", "Total Pending Payment",
        ]

        ws.append(headers)

        for row in data:
            ws.append([
                row["month"],
                row["employee_code"],
                row["employee_name"],

                row["due_fuel"],
                row["paid_fuel"],
                row["fuel_pending_due"],
                row["fuel_pending_payment"],

                row["due_incentive"],
                row["paid_incentive"],
                row["incentive_pending_due"],
                row["incentive_pending_payment"],

                row["due_weekly"],
                row["paid_weekly"],
                row["weekly_pending_due"],
                row["weekly_pending_payment"],

                row["due_cpp"],
                row["paid_cpp"],
                row["cpp_pending_due"],
                row["cpp_pending_payment"],

                row["due_arrear_free"],
                row["paid_arrear_free"],
                row["arrear_pending_due"],
                row["arrear_pending_payment"],

                row["total_due"],
                row["total_payment"],
                row["total_pending_due"],
                row["total_pending_payment"],
            ])

    else:
        headers = [
            "Month", "Employee Code", "Name of Employee",
            "Total Due", "Total Payment",
            "Total Pending Due", "Total Pending Payment",
        ]

        ws.append(headers)

        for row in data:
            ws.append([
                row["month"],
                row["employee_code"],
                row["employee_name"],
                row["total_due"],
                row["total_payment"],
                row["total_pending_due"],
                row["total_pending_payment"],
            ])

    response = HttpResponse(
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    if report_type == "detail":
        response["Content-Disposition"] = 'attachment; filename="Incentive_Due_vs_Payment_Detail.xlsx"'
    else:
        response["Content-Disposition"] = 'attachment; filename="Incentive_Due_vs_Payment_Summary.xlsx"'

    wb.save(response)
    return response

# =========================================================
# EMPLOYEE INCENTIVE LEDGER
# New search-based employee ledger report.
# Future changes for this screen should be made in this section only.
# =========================================================

def build_employee_incentive_ledger(search="", as_on_month="", report_type="summary"):
    """
    Employee-wise ledger builder.

    Summary:
    - One row per Due Month.
    - Payments are shown horizontally/month-wise.
    - Payment considered only where payment_month <= selected As On Month.

    Detail:
    - Component-wise rows for Fuel, Incentive, Weekly, CPP, Arrear Free.
    """

    summary_rows = []
    detail_rows = []

    totals = {
        "total_due": Decimal("0.00"),
        "total_payment": Decimal("0.00"),
        "pending_payment": Decimal("0.00"),
        "pending_due": Decimal("0.00"),
    }

    detail_totals = {
        "total_due": Decimal("0.00"),
        "total_payment": Decimal("0.00"),
        "pending_payment": Decimal("0.00"),
        "pending_due": Decimal("0.00"),
    }

    employee_name = ""

    if not search:
        return employee_name, summary_rows, detail_rows, totals, detail_totals

    dues = IncentiveDue.objects.filter(
        Q(employee_code__icontains=search) |
        Q(employee_name__icontains=search)
    ).order_by("employee_code", "month")

    if not dues.exists():
        return employee_name, summary_rows, detail_rows, totals, detail_totals

    employee_code = dues.first().employee_code
    employee_name = dues.first().employee_name

    component_fields = [
        ("fuel", "Fuel"),
        ("incentive", "Incentive"),
        ("weekly", "Weekly"),
        ("cpp", "CPP"),
        ("arrear_free", "Arrear Free"),
    ]

    for due in dues:
        payments_qs = IncentivePayment.objects.filter(
            employee_code=employee_code,
            due_month=due.month
        )

        if as_on_month:
            payments_qs = payments_qs.filter(payment_month__lte=as_on_month)

        payments = payments_qs.order_by("payment_month", "payment_date")

        payment_details = []
        total_payment = Decimal("0.00")

        for pay in payments:
            paid_amount = pay.total_payment or Decimal("0.00")

            payment_details.append({
                "payment_month": pay.payment_month,
                "payment_date": pay.payment_date,
                "amount": paid_amount,
            })

            total_payment += paid_amount

        total_due = due.total_due or Decimal("0.00")
        pending_due, pending_payment = calc_pending(total_due, total_payment)

        if pending_payment > 0:
            remarks = "Pending"
        elif pending_due > 0:
            remarks = "Excess Paid"
        else:
            remarks = "Cleared"

        summary_rows.append({
            "due_month": due.month,
            "due_amount": total_due,
            "payment_details": payment_details,
            "total_payment": total_payment,
            "pending_payment": pending_payment,
            "pending_due": pending_due,
            "remarks": remarks,
            "employee_code": employee_code,
        })

        totals["total_due"] += total_due
        totals["total_payment"] += total_payment
        totals["pending_payment"] += pending_payment
        totals["pending_due"] += pending_due

        for field_name, component_name in component_fields:
            component_due = getattr(due, field_name) or Decimal("0.00")
            component_payment = Decimal("0.00")
            component_payment_details = []

            for pay in payments:
                paid_component_amount = getattr(pay, field_name) or Decimal("0.00")

                if paid_component_amount != Decimal("0.00"):
                    component_payment_details.append({
                        "payment_month": pay.payment_month,
                        "payment_date": pay.payment_date,
                        "amount": paid_component_amount,
                    })

                component_payment += paid_component_amount

            comp_pending_due, comp_pending_payment = calc_pending(
                component_due,
                component_payment
            )

            if comp_pending_payment > 0:
                comp_remarks = "Pending"
            elif comp_pending_due > 0:
                comp_remarks = "Excess Paid"
            else:
                comp_remarks = "Cleared"

            detail_rows.append({
                "due_month": due.month,
                "component": component_name,
                "due_amount": component_due,
                "payment_details": component_payment_details,
                "total_payment": component_payment,
                "pending_payment": comp_pending_payment,
                "pending_due": comp_pending_due,
                "remarks": comp_remarks,
            })

            detail_totals["total_due"] += component_due
            detail_totals["total_payment"] += component_payment
            detail_totals["pending_payment"] += comp_pending_payment
            detail_totals["pending_due"] += comp_pending_due

    return employee_name, summary_rows, detail_rows, totals, detail_totals


def employee_incentive_ledger(request):
    search = request.GET.get("search", "").strip()
    as_on_month = request.GET.get("as_on", "").strip()
    report_type = request.GET.get("report_type", "summary")

    employee_name, summary_rows, detail_rows, totals, detail_totals = build_employee_incentive_ledger(
        search=search,
        as_on_month=as_on_month,
        report_type=report_type,
    )

    return render(request, "incentives/employee_incentive_ledger.html", {
        "search": search,
        "employee_code": summary_rows[0]["employee_code"] if summary_rows else "",
        "employee_name": employee_name,
        "as_on_month": as_on_month,
        "report_type": report_type,
        "summary_rows": summary_rows,
        "detail_rows": detail_rows,
        "totals": totals,
        "detail_totals": detail_totals,
    })


def employee_incentive_ledger_excel(request):
    search = request.GET.get("search", "").strip()
    as_on_month = request.GET.get("as_on", "").strip()
    report_type = request.GET.get("report_type", "summary")

    employee_name, summary_rows, detail_rows, totals, detail_totals = build_employee_incentive_ledger(
        search=search,
        as_on_month=as_on_month,
        report_type=report_type,
    )

    employee_code = summary_rows[0]["employee_code"] if summary_rows else search
    wb = Workbook()

    # -----------------------------
    # Sheet 1: Summary Ledger
    # -----------------------------
    ws = wb.active
    ws.title = "Summary Ledger"

    ws.append([f"Employee ID: {employee_code}, Employee Name: {employee_name}"])
    ws.append([f"As On Month: {as_on_month}"])
    ws.append([])
    ws.append([
        "Due Month",
        "Due Amount",
        "Payment Details",
        "Total Payment",
        "Pending Payment",
        "Pending Due",
        "Remarks",
    ])

    for row in summary_rows:
        payment_text = ", ".join([
            f'{p["payment_month"]}: {p["amount"]}'
            for p in row["payment_details"]
        ])

        ws.append([
            row["due_month"],
            row["due_amount"],
            payment_text,
            row["total_payment"],
            row["pending_payment"],
            row["pending_due"],
            row["remarks"],
        ])

    ws.append([
        "TOTAL",
        totals["total_due"],
        "",
        totals["total_payment"],
        totals["pending_payment"],
        totals["pending_due"],
        "",
    ])

    # -----------------------------
    # Sheet 2: Detail Ledger
    # -----------------------------
    ws2 = wb.create_sheet("Detail Ledger")

    ws2.append([f"Employee ID: {employee_code}, Employee Name: {employee_name}"])
    ws2.append([f"As On Month: {as_on_month}"])
    ws2.append([])
    ws2.append([
        "Due Month",
        "Incentive Type",
        "Due Amount",
        "Payment Details",
        "Total Payment",
        "Pending Payment",
        "Pending Due",
        "Remarks",
    ])

    for row in detail_rows:
        payment_text = ", ".join([
            f'{p["payment_month"]}: {p["amount"]}'
            for p in row["payment_details"]
        ])

        ws2.append([
            row["due_month"],
            row["component"],
            row["due_amount"],
            payment_text,
            row["total_payment"],
            row["pending_payment"],
            row["pending_due"],
            row["remarks"],
        ])

    ws2.append([
        "TOTAL",
        "",
        detail_totals["total_due"],
        "",
        detail_totals["total_payment"],
        detail_totals["pending_payment"],
        detail_totals["pending_due"],
        "",
    ])

    response = HttpResponse(
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    response["Content-Disposition"] = f'attachment; filename="Employee_Incentive_Ledger_{employee_code}.xlsx"'

    wb.save(response)
    return response

def bonus_vs_payment_recon(request):
    selected_month = request.GET.get("month", "")
    as_on_month = request.GET.get("as_on", "")
    report_type = request.GET.get("report_type", "summary")

    recon_data, totals = build_bonus_vs_payment_data(
        selected_month=selected_month,
        as_on_month=as_on_month,
    )

    return render(request, "incentives/bonus_vs_payment_recon.html", {
        "recon_data": recon_data,
        "totals": totals,
        "selected_month": selected_month,
        "as_on_month": as_on_month,
        "report_type": report_type,
    })

def bonus_vs_payment_excel(request):
    selected_month = request.GET.get("month", "")
    as_on_month = request.GET.get("as_on", "")

    recon_data, totals = build_bonus_vs_payment_data(
        selected_month=selected_month,
        as_on_month=as_on_month,
    )

    wb = Workbook()
    ws = wb.active
    ws.title = "Bonus vs Payment"

    ws.append(["Bonus vs Incentive Payment Reconciliation"])
    ws.append([f"Month: {selected_month}", f"As On: {as_on_month}"])
    ws.append([])

    headers = [
        "Month",
        "Employee Code",
        "Employee Name",
        "Bonus Due",
        "Incentive Payment",
        "Pending Due",
        "Pending Payment",
        "Remarks",
    ]

    ws.append(headers)

    for row in recon_data:
        ws.append([
            row["month"],
            row["employee_code"],
            row["employee_name"],
            row["bonus_due"],
            row["payment"],
            row["pending_due"],
            row["pending_payment"],
            row["as_on_pending_due"],
            row["as_on_pending_payment"],
            row["exp_booked"],
            row["remarks"],
        ])

    ws.append([
        "TOTAL",
        "",
        "",
        totals["bonus_due"],
        totals["payment"],
        totals["pending_due"],
        totals["pending_payment"],
        totals["as_on_pending_due"],
        totals["as_on_pending_payment"],
        totals["exp_booked"],
        "",
    ])

    response = HttpResponse(
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    response["Content-Disposition"] = 'attachment; filename="Bonus_vs_Incentive_Payment.xlsx"'

    wb.save(response)
    return response


# =========================================================
# BONUS VS INCENTIVE PAYMENT RECONCILIATION
# Monthly logic kept same.
# Quarterly logic added separately.
# =========================================================

def get_fy_months(financial_year, quarter=""):
    """
    financial_year example: 2026-27

    Q1 = Apr-Jun
    Q2 = Jul-Sep
    Q3 = Oct-Dec
    Q4 = Jan-Mar
    """

    if not financial_year or "-" not in financial_year:
        return []

    start_year = int(financial_year.split("-")[0])
    next_year = start_year + 1

    quarter_map = {
        "Q1": [f"{start_year}-04", f"{start_year}-05", f"{start_year}-06"],
        "Q2": [f"{start_year}-07", f"{start_year}-08", f"{start_year}-09"],
        "Q3": [f"{start_year}-10", f"{start_year}-11", f"{start_year}-12"],
        "Q4": [f"{next_year}-01", f"{next_year}-02", f"{next_year}-03"],
    }

    if quarter:
        return quarter_map.get(quarter, [])

    months = []
    for q in ["Q1", "Q2", "Q3", "Q4"]:
        months.extend(quarter_map[q])

    return months


def get_quarter_from_month(month):
    year = int(month[:4])
    month_no = int(month[5:7])

    if month_no in [4, 5, 6]:
        return "Q1"
    elif month_no in [7, 8, 9]:
        return "Q2"
    elif month_no in [10, 11, 12]:
        return "Q3"
    else:
        return "Q4"


def get_financial_year_from_month(month):
    year = int(month[:4])
    month_no = int(month[5:7])

    if month_no >= 4:
        return f"{year}-{str(year + 1)[-2:]}"
    else:
        return f"{year - 1}-{str(year)[-2:]}"


def month_range_list(start_month, end_month):
    months = []

    y = int(start_month[:4])
    m = int(start_month[5:7])

    end_y = int(end_month[:4])
    end_m = int(end_month[5:7])

    while (y < end_y) or (y == end_y and m <= end_m):
        months.append(f"{y}-{m:02d}")

        m += 1
        if m == 13:
            m = 1
            y += 1

    return months


def build_bonus_vs_payment_data(selected_month="", as_on_month=""):
    recon_data = []

    totals = {
        "bonus_due": Decimal("0.00"),
        "payment": Decimal("0.00"),
        "pending_due": Decimal("0.00"),
        "pending_payment": Decimal("0.00"),
        "as_on_pending_due": Decimal("0.00"),
        "as_on_pending_payment": Decimal("0.00"),
        "exp_booked": Decimal("0.00"),
    }

    if as_on_month:
        calc_until_month = as_on_month
    elif selected_month:
        calc_until_month = selected_month
    else:
        last_bonus = BonusDue.objects.order_by("-month").first()
        last_payment = IncentivePayment.objects.order_by("-payment_month").first()

        months_available = []
        if last_bonus:
            months_available.append(last_bonus.month)
        if last_payment:
            months_available.append(last_payment.payment_month)

        calc_until_month = max(months_available) if months_available else ""

    if not calc_until_month:
        return recon_data, totals

    first_bonus = BonusDue.objects.order_by("month").first()
    first_payment = IncentivePayment.objects.order_by("due_month").first()

    start_months = []
    if first_bonus:
        start_months.append(first_bonus.month)
    if first_payment:
        start_months.append(first_payment.due_month)

    if not start_months:
        return recon_data, totals

    start_month = min(start_months)
    all_months = month_range_list(start_month, calc_until_month)

    employee_codes = sorted(set(
        list(BonusDue.objects.values_list("employee_code", flat=True)) +
        list(IncentivePayment.objects.values_list("employee_code", flat=True)) +
        list(QuarterExpenseBooking.objects.values_list("employee_code", flat=True))
    ))

    for employee_code in employee_codes:
        name_obj = (
            BonusDue.objects.filter(employee_code=employee_code).first()
            or IncentivePayment.objects.filter(employee_code=employee_code).first()
            or QuarterExpenseBooking.objects.filter(employee_code=employee_code).first()
        )

        employee_name = name_obj.employee_name if name_obj else ""
        running_balance = Decimal("0.00")

        for month in all_months:
            bonus_obj = BonusDue.objects.filter(
                month=month,
                employee_code=employee_code
            ).first()

            bonus_due = bonus_obj.amount if bonus_obj else Decimal("0.00")

            payments_qs = IncentivePayment.objects.filter(
                employee_code=employee_code,
                due_month=month,
            )

            if as_on_month:
                payments_qs = payments_qs.filter(payment_month__lte=as_on_month)

            payment = payments_qs.aggregate(
                total_payment=Sum("total_payment")
            )["total_payment"] or Decimal("0.00")

            pending_due, pending_payment = calc_pending(bonus_due, payment)

            financial_year = get_financial_year_from_month(month)
            quarter = get_quarter_from_month(month)
            quarter_months = get_fy_months(financial_year, quarter)
            quarter_end_month = quarter_months[-1] if quarter_months else ""

            exp_booked = Decimal("0.00")

            if month == quarter_end_month:
                exp_booked = QuarterExpenseBooking.objects.filter(
                    financial_year=financial_year,
                    quarter=quarter,
                    employee_code=employee_code,
                ).aggregate(
                    total_exp=Sum("exp_booked")
                )["total_exp"] or Decimal("0.00")

            running_balance = (
                running_balance
                + pending_payment
                - pending_due
                + exp_booked
            )

            if running_balance > 0:
                as_on_pending_payment = running_balance
                as_on_pending_due = Decimal("0.00")
            elif running_balance < 0:
                as_on_pending_payment = Decimal("0.00")
                as_on_pending_due = abs(running_balance)
            else:
                as_on_pending_payment = Decimal("0.00")
                as_on_pending_due = Decimal("0.00")

            if running_balance > 0:
                remarks = "Pending Payment Carry Forward"
            elif running_balance < 0:
                remarks = "Expense Booking Required"
            else:
                remarks = "Cleared"

            should_show = False

            if selected_month:
                should_show = month == selected_month
            else:
                should_show = (
                    bonus_due != Decimal("0.00")
                    or payment != Decimal("0.00")
                    or pending_due != Decimal("0.00")
                    or pending_payment != Decimal("0.00")
                    or as_on_pending_due != Decimal("0.00")
                    or as_on_pending_payment != Decimal("0.00")
                    or exp_booked != Decimal("0.00")
                )

            if should_show:
                row = {
                    "month": month,
                    "employee_code": employee_code,
                    "employee_name": employee_name,
                    "bonus_due": bonus_due,
                    "payment": payment,
                    "pending_due": pending_due,
                    "pending_payment": pending_payment,
                    "as_on_pending_due": as_on_pending_due,
                    "as_on_pending_payment": as_on_pending_payment,
                    "exp_booked": exp_booked,
                    "remarks": remarks,
                }

                recon_data.append(row)

                totals["bonus_due"] += bonus_due
                totals["payment"] += payment
                totals["pending_due"] += pending_due
                totals["pending_payment"] += pending_payment
                totals["exp_booked"] += exp_booked

        if running_balance > 0:
            totals["as_on_pending_payment"] += running_balance
        elif running_balance < 0:
            totals["as_on_pending_due"] += abs(running_balance)

    return recon_data, totals

def build_bonus_vs_payment_quarter_data(financial_year="", selected_quarter=""):
    recon_data = []

    totals = {
        "bonus": Decimal("0.00"),
        "payment": Decimal("0.00"),
        "pending_due": Decimal("0.00"),
        "pending_payment": Decimal("0.00"),
        "carry_forward": Decimal("0.00"),
        "exp_booked": Decimal("0.00"),
        "current_quarter_pending_payment": Decimal("0.00"),
    }

    all_fy_months = get_fy_months(financial_year, "")

    if not all_fy_months:
        return recon_data, totals

    # Pick employees from Bonus + Payment + Expense Booking
    bonus_codes = set(
        BonusDue.objects.filter(month__in=all_fy_months)
        .values_list("employee_code", flat=True)
    )

    payment_codes = set(
        IncentivePayment.objects.filter(due_month__in=all_fy_months)
        .values_list("employee_code", flat=True)
    )

    expense_codes = set(
        QuarterExpenseBooking.objects.filter(financial_year=financial_year)
        .values_list("employee_code", flat=True)
    )

    employee_codes = sorted(bonus_codes.union(payment_codes).union(expense_codes))

    quarters_to_process = ["Q1", "Q2", "Q3", "Q4"]

    for employee_code in employee_codes:

        name_obj = (
            BonusDue.objects.filter(employee_code=employee_code).first()
            or IncentivePayment.objects.filter(employee_code=employee_code).first()
            or QuarterExpenseBooking.objects.filter(employee_code=employee_code).first()
        )

        employee_name = name_obj.employee_name if name_obj else ""

        carry_forward_pending_payment = Decimal("0.00")

        for quarter in quarters_to_process:
            quarter_months = get_fy_months(financial_year, quarter)
            quarter_end_month = quarter_months[-1]

            bonus_amount = BonusDue.objects.filter(
                employee_code=employee_code,
                month__in=quarter_months
            ).aggregate(
                total_bonus=Sum("amount")
            )["total_bonus"] or Decimal("0.00")

            payment_amount = IncentivePayment.objects.filter(
                employee_code=employee_code,
                due_month__in=quarter_months,
                payment_month__lte=quarter_end_month,
            ).aggregate(
                total_payment=Sum("total_payment")
            )["total_payment"] or Decimal("0.00")

            pending_due, pending_payment = calc_pending(bonus_amount, payment_amount)

            exp_booked = QuarterExpenseBooking.objects.filter(
                financial_year=financial_year,
                quarter=quarter,
                employee_code=employee_code,
            ).aggregate(
                total_exp=Sum("exp_booked")
            )["total_exp"] or Decimal("0.00")

            current_quarter_pending_payment = (
                carry_forward_pending_payment
                + pending_payment
                - pending_due
                + exp_booked
            )

            should_show = False

            if selected_quarter:
                should_show = quarter == selected_quarter
            else:
                should_show = True

            has_value = any([
                bonus_amount != Decimal("0.00"),
                payment_amount != Decimal("0.00"),
                pending_due != Decimal("0.00"),
                pending_payment != Decimal("0.00"),
                carry_forward_pending_payment != Decimal("0.00"),
                exp_booked != Decimal("0.00"),
                current_quarter_pending_payment != Decimal("0.00"),
            ])

            if should_show and has_value:
                recon_data.append({
                    "quarter": quarter,
                    "employee_code": employee_code,
                    "employee_name": employee_name,
                    "bonus": bonus_amount,
                    "payment": payment_amount,
                    "pending_due": pending_due,
                    "pending_payment": pending_payment,
                    "carry_forward": carry_forward_pending_payment,
                    "exp_booked": exp_booked,
                    "current_quarter_pending_payment": current_quarter_pending_payment,
                })

                totals["bonus"] += bonus_amount
                totals["payment"] += payment_amount
                totals["pending_due"] += pending_due
                totals["pending_payment"] += pending_payment
                totals["carry_forward"] += carry_forward_pending_payment
                totals["exp_booked"] += exp_booked
                totals["current_quarter_pending_payment"] += current_quarter_pending_payment

            # Carry forward only pending payment balance.
            # Negative balance means expense booking required, not pending payment carry forward.
            if current_quarter_pending_payment > 0:
                carry_forward_pending_payment = current_quarter_pending_payment
            else:
                carry_forward_pending_payment = Decimal("0.00")

    return recon_data, totals

def bonus_vs_payment_recon(request):
    report_mode = request.GET.get("report_mode", "monthly")
    selected_month = request.GET.get("month", "")
    as_on_month = request.GET.get("as_on", "")
    report_type = request.GET.get("report_type", "summary")

    financial_year = request.GET.get("financial_year", "")
    selected_quarter = request.GET.get("quarter", "")

    if report_mode == "quarterly":
        recon_data, totals = build_bonus_vs_payment_quarter_data(
            financial_year=financial_year,
            selected_quarter=selected_quarter,
        )
    else:
        recon_data, totals = build_bonus_vs_payment_data(
            selected_month=selected_month,
            as_on_month=as_on_month,
        )

    return render(request, "incentives/bonus_vs_payment_recon.html", {
        "report_mode": report_mode,
        "recon_data": recon_data,
        "totals": totals,
        "selected_month": selected_month,
        "as_on_month": as_on_month,
        "report_type": report_type,
        "financial_year": financial_year,
        "selected_quarter": selected_quarter,
    })


def bonus_vs_payment_excel(request):
    report_mode = request.GET.get("report_mode", "monthly")
    selected_month = request.GET.get("month", "")
    as_on_month = request.GET.get("as_on", "")

    financial_year = request.GET.get("financial_year", "")
    selected_quarter = request.GET.get("quarter", "")

    wb = Workbook()
    ws = wb.active

    if report_mode == "quarterly":
        recon_data, totals = build_bonus_vs_payment_quarter_data(
            financial_year=financial_year,
            selected_quarter=selected_quarter,
        )

        ws.title = "Quarterly Bonus Recon"

        headers = [
            "Quarter",
            "Employee Code",
            "Employee Name",
            "Bonus",
            "Payment",
            "Pending Due",
            "Pending Payment",
            "Carried Forward Pending Payment",
            "Exp. Booked",
            "Current Quarter Pending Payment",
        ]

        ws.append(headers)

        for row in recon_data:
            ws.append([
                row["quarter"],
                row["employee_code"],
                row["employee_name"],
                row["bonus"],
                row["payment"],
                row["pending_due"],
                row["pending_payment"],
                row["carry_forward"],
                row["exp_booked"],
                row["current_quarter_pending_payment"],
            ])

        ws.append([
            "TOTAL",
            "",
            "",
            totals["bonus"],
            totals["payment"],
            totals["pending_due"],
            totals["pending_payment"],
            totals["carry_forward"],
            totals["exp_booked"],
            totals["current_quarter_pending_payment"],
        ])

        filename = "Quarterly_Bonus_vs_Incentive_Payment.xlsx"

    else:
        recon_data, totals = build_bonus_vs_payment_data(
            selected_month=selected_month,
            as_on_month=as_on_month,
        )

        ws.title = "Bonus vs Payment"

        headers = [
            "Month",
            "Employee Code",
            "Employee Name",
            "Bonus Due",
            "Incentive Payment",
            "Pending Due",
            "Pending Payment",
            "As on Pending Due",
            "As on Pending Payment",
            "Exp. Booked",
            "Remarks",
        ]

        ws.append(headers)

        for row in recon_data:
            ws.append([
                row["month"],
                row["employee_code"],
                row["employee_name"],
                row["bonus_due"],
                row["payment"],
                row["pending_due"],
                row["pending_payment"],
                row["remarks"],
            ])

        ws.append([
            "TOTAL",
            "",
            "",
            totals["bonus_due"],
            totals["payment"],
            totals["pending_due"],
            totals["pending_payment"],
            "",
        ])

        filename = "Bonus_vs_Incentive_Payment.xlsx"

    response = HttpResponse(
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    response["Content-Disposition"] = f'attachment; filename="{filename}"'

    wb.save(response)
    return response

def quarter_expense_upload(request):
    if request.method == "POST":
        excel_file = request.FILES.get("excel_file")

        if not excel_file:
            messages.error(request, "Please upload Quarter Expense Booking Excel file.")
            return redirect("quarter_expense_upload")

        try:
            df = pd.read_excel(excel_file)
            df.columns = df.columns.astype(str).str.strip()

            missing = [col for col in QUARTER_EXPENSE_COLUMNS if col not in df.columns]
            if missing:
                messages.error(request, "Missing columns: " + ", ".join(missing))
                return redirect("quarter_expense_upload")

            for _, row in df.iterrows():
                financial_year = clean_text(row["Financial Year"])
                quarter = clean_text(row["Quarter"]).upper()
                employee_code = clean_employee_code(row["Employee Code"])

                if not financial_year or not quarter or not employee_code:
                    continue

                QuarterExpenseBooking.objects.update_or_create(
                    financial_year=financial_year,
                    quarter=quarter,
                    employee_code=employee_code,
                    defaults={
                        "employee_name": clean_text(row["Name of Employee"]),
                        "exp_booked": clean_amount(row["Exp. Booked"]),
                        "remarks": clean_text(row["Remarks"]),
                    }
                )

            messages.success(request, "Quarter Expense Booking uploaded successfully.")
            return redirect("quarter_expense_upload")

        except Exception as e:
            messages.error(request, f"Upload failed: {str(e)}")
            return redirect("quarter_expense_upload")

    data = QuarterExpenseBooking.objects.all().order_by("-uploaded_at")

    return render(request, "incentives/quarter_expense_upload.html", {
        "data": data,
    })