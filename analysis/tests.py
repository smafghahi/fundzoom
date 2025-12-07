from django.test import TestCase
from .models import AnalysisRun, FundRanking

class RankingTestCase(TestCase):
    def setUp(self):
        self.run = AnalysisRun.objects.create(description="Test Run")
        FundRanking.objects.create(
            fund_name="Fund A",
            total_decisions=10,
            win_rate=50.0,
            net_performance=1000000,
            run=self.run
        )

    def test_ranking_creation(self):
        """تست اینکه رکورد رتبه‌بندی به درستی ایجاد شده است"""
        fund = FundRanking.objects.get(fund_name="Fund A")
        self.assertEqual(fund.win_rate, 50.0)
        self.assertEqual(fund.run, self.run)