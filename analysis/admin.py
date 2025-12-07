from django.contrib import admin
from .models import AnalysisRun, Transaction, FundRanking, AdvancedMetric

@admin.register(AnalysisRun)
class AnalysisRunAdmin(admin.ModelAdmin):
    list_display = ('id', 'created_at', 'description')

@admin.register(FundRanking)
class FundRankingAdmin(admin.ModelAdmin):
    list_display = ('fund_name', 'win_rate', 'net_performance')
    search_fields = ('fund_name',)

@admin.register(AdvancedMetric)
class AdvancedMetricAdmin(admin.ModelAdmin):
    list_display = ('fund_name', 'turnover_rate', 'leader_score')