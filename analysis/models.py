from django.db import models

class AnalysisRun(models.Model):
    created_at = models.DateTimeField(auto_now_add=True)
    description = models.CharField(max_length=255, blank=True, default="Manual ETL Run")

    def __str__(self):
        return f"Run {self.id} ({self.created_at.strftime('%Y-%m-%d %H:%M')})"

class FundRanking(models.Model):
    run = models.ForeignKey(AnalysisRun, on_delete=models.CASCADE)
    fund_name = models.CharField(max_length=255)
    fund_type = models.CharField(max_length=100, default='نامشخص', db_index=True)
    
    # --- فیلدهای جدید اطلاعات شناسنامه‌ای ---
    reg_number = models.CharField(max_length=50, blank=True, null=True, verbose_name="شماره ثبت")
    national_id = models.CharField(max_length=50, blank=True, null=True, verbose_name="شناسه ملی")
    start_date = models.CharField(max_length=20, blank=True, null=True, verbose_name="تاریخ شروع فعالیت")
    
    total_decisions = models.IntegerField()
    win_rate = models.FloatField()
    net_performance = models.FloatField()
    total_rel_return = models.FloatField(default=0)

    class Meta:
        indexes = [models.Index(fields=['fund_name']), models.Index(fields=['fund_type'])]

class Transaction(models.Model):
    run = models.ForeignKey(AnalysisRun, on_delete=models.CASCADE)
    fund_name = models.CharField(max_length=255)
    fund_type = models.CharField(max_length=100, default='نامشخص', db_index=True)
    stock_name = models.CharField(max_length=255)
    change_date = models.CharField(max_length=20)
    change_type = models.CharField(max_length=10)
    change_shares = models.FloatField()
    change_value = models.FloatField()
    pnl_absolute = models.FloatField()
    pnl_relative = models.FloatField()
    price_at_change = models.FloatField(default=0)

    class Meta:
        indexes = [models.Index(fields=['fund_name', 'change_type']), models.Index(fields=['fund_type'])]

class AdvancedMetric(models.Model):
    run = models.ForeignKey(AnalysisRun, on_delete=models.CASCADE)
    fund_name = models.CharField(max_length=255)
    fund_type = models.CharField(max_length=100, default='نامشخص')
    turnover_rate = models.FloatField(default=0)
    avg_hhi = models.FloatField(default=0)
    leader_score = models.IntegerField(default=0)
    shaky_hand_score = models.FloatField(default=0)
    missed_gains = models.FloatField(default=0)

class HHISeries(models.Model):
    run = models.ForeignKey(AnalysisRun, on_delete=models.CASCADE)
    fund_name = models.CharField(max_length=255)
    fund_type = models.CharField(max_length=100, default='نامشخص')
    date = models.CharField(max_length=20)
    hhi_value = models.FloatField()

class ImitationEdge(models.Model):
    run = models.ForeignKey(AnalysisRun, on_delete=models.CASCADE)
    source_fund = models.CharField(max_length=255)
    target_fund = models.CharField(max_length=255)
    weight = models.IntegerField()

class SimilarityScore(models.Model):
    run = models.ForeignKey(AnalysisRun, on_delete=models.CASCADE)
    fund_a = models.CharField(max_length=255)
    fund_b = models.CharField(max_length=255)
    score = models.FloatField()