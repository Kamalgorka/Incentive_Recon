from django.db import models


class UploadRepository(models.Model):
    UPLOAD_TYPES = [
        ("BONUS", "Bonus"),
        ("INCENTIVE_DUE", "Incentive Due"),
        ("INCENTIVE_PAYMENT", "Incentive Payment"),
    ]

    upload_year = models.CharField(max_length=4)
    upload_month = models.CharField(max_length=7)  # YYYY-MM
    upload_type = models.CharField(max_length=30, choices=UPLOAD_TYPES)
    file_name = models.CharField(max_length=255)
    file_path = models.CharField(max_length=500, blank=True, null=True)
    total_records = models.IntegerField(default=0)
    uploaded_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.upload_month} - {self.upload_type} - {self.file_name}"


class BonusDue(models.Model):
    upload_repo = models.ForeignKey(UploadRepository, on_delete=models.CASCADE, null=True, blank=True)
    month = models.CharField(max_length=7)
    employee_code = models.CharField(max_length=50)
    employee_name = models.CharField(max_length=150)
    amount = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    uploaded_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ("month", "employee_code")


class IncentiveDue(models.Model):
    upload_repo = models.ForeignKey(UploadRepository, on_delete=models.CASCADE, null=True, blank=True)
    month = models.CharField(max_length=7)
    employee_code = models.CharField(max_length=50)
    employee_name = models.CharField(max_length=150)

    fuel = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    incentive = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    weekly = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    cpp = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    arrear_free = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    total_due = models.DecimalField(max_digits=14, decimal_places=2, default=0)

    uploaded_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ("month", "employee_code")

    def save(self, *args, **kwargs):
        self.total_due = self.fuel + self.incentive + self.weekly + self.cpp + self.arrear_free
        super().save(*args, **kwargs)


class IncentivePayment(models.Model):
    upload_repo = models.ForeignKey(UploadRepository, on_delete=models.CASCADE, null=True, blank=True)

    # Old field kept for compatibility. It will store Due Month also.
    month = models.CharField(max_length=7, blank=True, null=True)

    due_month = models.CharField(max_length=7, blank=True, null=True)
    payment_date = models.DateField(blank=True, null=True)
    payment_month = models.CharField(max_length=7, blank=True, null=True)

    employee_code = models.CharField(max_length=50)
    employee_name = models.CharField(max_length=150)

    fuel = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    incentive = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    weekly = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    cpp = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    arrear_free = models.DecimalField(max_digits=14, decimal_places=2, default=0)
    total_payment = models.DecimalField(max_digits=14, decimal_places=2, default=0)

    uploaded_at = models.DateTimeField(auto_now_add=True)

    def save(self, *args, **kwargs):
        self.total_payment = self.fuel + self.incentive + self.weekly + self.cpp + self.arrear_free
        super().save(*args, **kwargs)

class QuarterExpenseBooking(models.Model):
    financial_year = models.CharField(max_length=7)
    quarter = models.CharField(max_length=2)
    employee_code = models.CharField(max_length=50)
    employee_name = models.CharField(max_length=255, blank=True)
    exp_booked = models.DecimalField(max_digits=12, decimal_places=2, default=0)
    remarks = models.TextField(blank=True)
    uploaded_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        unique_together = ("financial_year", "quarter", "employee_code")

    def __str__(self):
        return f"{self.financial_year} {self.quarter} - {self.employee_code}"