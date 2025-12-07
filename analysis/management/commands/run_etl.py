from django.core.management.base import BaseCommand
from analysis.models import (AnalysisRun, FundRanking, Transaction, 
                             AdvancedMetric, HHISeries, ImitationEdge, SimilarityScore)
from analysis.logic import (load_and_process_data, calculate_rankings, 
                            calculate_advanced_metrics, calculate_network_and_similarity)
import pandas as pd
from django.db import transaction
import os

class Command(BaseCommand):
    help = 'اجرای فرآیند ETL با پشتیبانی از اطلاعات کامل شناسنامه‌ای صندوق‌ها'

    def handle(self, *args, **options):
        # مسیر فایل‌ها
        prices_path = "data/StockPrc.xlsx"
        portfolio_path = "data/Portfolio_Allocation_Value.xlsx"
        # نام فایل اطلاعات صندوق (می‌تواند csv یا xlsx باشد)
        funds_info_path = "data/Funds_Reg_Info.csv"
        
        if not os.path.exists(prices_path) or not os.path.exists(portfolio_path):
            self.stdout.write(self.style.ERROR("❌ فایل‌های داده اصلی (قیمت و پرتفوی) یافت نشدند."))
            return

        # ---------------------------------------------------------
        # 0. بارگذاری اطلاعات کامل صندوق‌ها (نوع، شناسه، ثبت و...)
        # ---------------------------------------------------------
        self.stdout.write("⏳ 0. Loading Fund Registry Info...")
        fund_info_map = {} # ساختار: { 'FundName': {'type':..., 'reg':..., 'nat':..., 'start':...} }
        
        if os.path.exists(funds_info_path):
            try:
                # خواندن فایل با مدیریت فرمت‌های مختلف
                if funds_info_path.endswith('.csv'):
                    try:
                        # تلاش اول: utf-8-sig (استاندارد اکسل برای فارسی)
                        info_df = pd.read_csv(funds_info_path, encoding='utf-8-sig')
                    except:
                        # تلاش دوم: cp1256 (ویندوز فارسی)
                        info_df = pd.read_csv(funds_info_path, encoding='cp1256')
                else:
                    info_df = pd.read_excel(funds_info_path)
                
                # نرمال‌سازی نام ستون‌ها (حذف فاصله اضافی)
                info_df.columns = [c.strip() for c in info_df.columns]
                
                # بررسی وجود ستون‌های لازم
                required_cols = ['اسم صندوق', 'نوع صندوق']
                if not all(col in info_df.columns for col in required_cols):
                    self.stdout.write(self.style.WARNING(f"   ⚠️ ستون‌های مورد نیاز در فایل یافت نشد. ستون‌های موجود: {list(info_df.columns)}"))
                
                # پر کردن دیکشنری اطلاعات
                for _, row in info_df.iterrows():
                    # تمیزکاری نام صندوق (حذف نیم‌فاصله و فاصله‌های اضافی)
                    name = str(row['اسم صندوق']).strip().replace('\u200c', ' ')
                    
                    fund_data = {
                        'type': str(row.get('نوع صندوق', 'نامشخص')).strip(),
                        'reg': str(row.get('شماره ثبت سازمان', '')).strip(),
                        'nat': str(row.get('شناسه ملی', '')).strip(),
                        'start': str(row.get('تاریخ شروع فعالیت', '')).strip()
                    }
                    fund_info_map[name] = fund_data
                    
                self.stdout.write(f"   ✅ اطلاعات {len(fund_info_map)} صندوق بارگذاری شد.")
                
            except Exception as e:
                self.stdout.write(self.style.WARNING(f"   ⚠️ خطا در خواندن فایل اطلاعات صندوق: {e}"))
        else:
             self.stdout.write(self.style.WARNING(f"   ⚠️ فایل {funds_info_path} یافت نشد. نوع صندوق‌ها «نامشخص» خواهد بود."))

        def get_fund_meta(fund_name):
            """بازگرداندن دیکشنری اطلاعات صندوق با جستجوی هوشمند"""
            clean_name = str(fund_name).strip().replace('\u200c', ' ')
            
            if clean_name in fund_info_map:
                return fund_info_map[clean_name]
            
            return {'type': 'نامشخص', 'reg': None, 'nat': None, 'start': None}

        # ---------------------------------------------------------
        # 1. پردازش داده‌های مالی (Logic)
        # ---------------------------------------------------------
        self.stdout.write("⏳ 1. Processing Excel Data (Logic)...")
        
        try:
            # الف) محاسبات اصلی
            df, dates = load_and_process_data(prices_path, portfolio_path)
            
            # فیلتر داده پرت (یکجا انجام می‌شود)
            outlier = "اختصاصی بازارگردانی یکم هامرز"
            df = df[df['Fund'] != outlier]
            
            # ب) محاسبات وابسته
            ranking_df = calculate_rankings(df)
            adv_df, hhi_ts = calculate_advanced_metrics(df, portfolio_path)
            
            # اعمال فیلتر پرت روی سایر دیتافریم‌ها
            ranking_df = ranking_df[ranking_df['Fund'] != outlier]
            adv_df = adv_df[adv_df['Fund'] != outlier]
            hhi_ts = hhi_ts[hhi_ts['Fund'] != outlier]
            
            # ج) محاسبات گراف و شباهت
            edges, similarities = calculate_network_and_similarity(df)
            
        except Exception as e:
            self.stdout.write(self.style.ERROR(f"❌ Error in calculations: {e}"))
            import traceback
            traceback.print_exc()
            return

        # ---------------------------------------------------------
        # 2. ذخیره در دیتابیس
        # ---------------------------------------------------------
        self.stdout.write("💾 2. Saving to Database...")
        
        with transaction.atomic():
            # حذف داده‌های قدیمی
            AnalysisRun.objects.all().delete()
            run_obj = AnalysisRun.objects.create(description="Manual ETL Run with Full Info")
            
            # 1. Transactions
            self.stdout.write("   - Saving Transactions...")
            batch_size = 5000
            objs = [
                Transaction(
                    fund_name=row['Fund'], 
                    fund_type=get_fund_meta(row['Fund'])['type'], # ذخیره نوع صندوق
                    stock_name=row['Stock'], change_date=row['Change_Date'],
                    change_type=row['Change_Type'], change_shares=row['Change_Shares'],
                    change_value=row['Change_Value'], pnl_absolute=row['PnL_Impact_Absolute'],
                    pnl_relative=row['PnL_Impact_Relative'], price_at_change=row['Price_At_Change'],
                    run=run_obj
                ) for _, row in df.iterrows()
            ]
            Transaction.objects.bulk_create(objs, batch_size=batch_size)
            
            # 2. Rankings (شامل اطلاعات کامل شناسنامه‌ای)
            self.stdout.write("   - Saving Rankings & Meta...")
            fund_rel = df.groupby('Fund')['PnL_Impact_Relative'].sum().reset_index()
            ranking_merged = pd.merge(ranking_df, fund_rel, on='Fund', how='left')
            
            objs = []
            for _, row in ranking_merged.iterrows():
                meta = get_fund_meta(row['Fund'])
                objs.append(FundRanking(
                    fund_name=row['Fund'],
                    fund_type=meta['type'],
                    reg_number=meta['reg'],      # ذخیره شماره ثبت
                    national_id=meta['nat'],     # ذخیره شناسه ملی
                    start_date=meta['start'],    # ذخیره تاریخ شروع
                    total_decisions=row['Total_Decisions'],
                    win_rate=row['Win_Rate'], net_performance=row['Net_Performance'],
                    total_rel_return=row.get('PnL_Impact_Relative', 0),
                    run=run_obj
                ))
            FundRanking.objects.bulk_create(objs)
            
            # 3. Advanced Metrics
            self.stdout.write("   - Saving Advanced Metrics...")
            objs = [
                AdvancedMetric(
                    fund_name=row['Fund'], 
                    fund_type=get_fund_meta(row['Fund'])['type'],
                    turnover_rate=row.get('Turnover_Rate', 0),
                    avg_hhi=row.get('Avg_HHI', 0), leader_score=row.get('Leader_Score', 0),
                    shaky_hand_score=row.get('Shaky_Hand_Score', 0),
                    missed_gains=row.get('Missed_Gains', 0),
                    run=run_obj
                ) for _, row in adv_df.iterrows()
            ]
            AdvancedMetric.objects.bulk_create(objs)
            
            # 4. HHI Series
            objs = [
                HHISeries(
                    fund_name=row['Fund'], 
                    fund_type=get_fund_meta(row['Fund'])['type'],
                    date=row['Date'], hhi_value=row['HHI'], run=run_obj
                ) for _, row in hhi_ts.iterrows()
            ]
            HHISeries.objects.bulk_create(objs, batch_size=batch_size)
            
            # 5. Network & Similarity
            self.stdout.write("   - Saving Network & Similarity...")
            objs = [ImitationEdge(source_fund=e['source'], target_fund=e['target'], weight=e['weight'], run=run_obj) for e in edges]
            ImitationEdge.objects.bulk_create(objs)
            objs = [SimilarityScore(fund_a=s['fund_a'], fund_b=s['fund_b'], score=s['score'], run=run_obj) for s in similarities]
            SimilarityScore.objects.bulk_create(objs, batch_size=batch_size)
            
        self.stdout.write(self.style.SUCCESS("✅ ETL completed successfully."))