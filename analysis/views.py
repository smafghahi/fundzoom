from django.shortcuts import render, redirect
from django.http import HttpResponse
from django.db.models import Sum, Avg, Count, F
from .models import Transaction, FundRanking, AdvancedMetric, HHISeries, ImitationEdge, SimilarityScore, AnalysisRun
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import networkx as nx
import io

# --- Helper Functions ---

def get_latest_run():
    """دریافت آخرین نسخه داده‌های پردازش شده"""
    return AnalysisRun.objects.last()

def get_all_fund_types():
    """لیست انواع صندوق‌ها برای فیلتر"""
    run = get_latest_run()
    if not run: return []
    types = FundRanking.objects.filter(run=run).values_list('fund_type', flat=True).distinct().order_by('fund_type')
    return [t for t in types if t and t != 'نامشخص']

def get_common_context(title, request, export_type=None, export_params=""):
    """
    داده‌های مشترک برای همه صفحات
    + اطلاعات مربوط به دکمه خروجی اکسل در هدر
    """
    run = get_latest_run()
    last_update = run.created_at.strftime('%Y/%m/%d %H:%M') if run else 'نامشخص'
    show_total = request.COOKIES.get('show_grand_total', 'false') == 'true'
    return {
        'page_title': title,
        'last_update': last_update,
        'show_total': show_total,
        'export_type': export_type,       # نوع داده برای دانلود (مثلا rankings)
        'export_params': export_params,   # پارامترهای اضافی (مثلا ?fund=X)
    }

def apply_global_filters(queryset, request, fund_field='fund_name', type_field='fund_type'):
    """اعمال فیلتر Grand Total و فیلتر چندگانه نوع صندوق"""
    
    # 1. Grand Total
    if request.COOKIES.get('show_grand_total', 'false') != 'true':
        queryset = queryset.exclude(**{fund_field: 'Grand Total'})
        
    # 2. Fund Type (Multi-Select)
    filter_cookie = request.COOKIES.get('filter_fund_types', '[]')
    try:
        selected_types = json.loads(urllib.parse.unquote(filter_cookie))
        if selected_types and isinstance(selected_types, list) and len(selected_types) > 0:
            # اگر لیست خالی نباشد، یعنی کاربر فیلتر کرده. پس فقط این انواع را نشان بده
            # اگر کاربر چیزی انتخاب نکند، یعنی "همه" را می‌خواهد (یا در فرانت هندل می‌شود)
            # در اینجا فرض بر این است: اگر لیست پر است، فیلتر کن.
            # برای مدل‌هایی که فیلد type ندارند خطا ندهد
            try:
                filter_kwargs = {f"{type_field}__in": selected_types}
                queryset = queryset.filter(**filter_kwargs)
            except: pass
    except: pass
            
    return queryset

def get_color_for_pnl(value):
    """تولید رنگ طیفی برای سود و زیان نسبی (سبز برای سود، قرمز برای زیان)"""
    # ورودی باید عدد درصدی باشد
    limit = 20.0 
    if value > limit: value = limit
    if value < -limit: value = -limit
    
    if value > 0:
        intensity = value / limit
        return f"rgba(16, 185, 129, {0.2 + intensity * 0.8})" # Green
    elif value < 0:
        intensity = abs(value) / limit
        return f"rgba(239, 68, 68, {0.2 + intensity * 0.8})" # Red
    else:
        return "rgba(255, 255, 255, 0)"

def prepare_transactions_data(queryset):
    """فرمت‌دهی داده‌های تراکنش‌ها برای نمایش در جدول + اصلاح فرمت درصد"""
    data = []
    for tx in queryset:
        # نکته کلیدی: تبدیل عدد اعشاری کوچک به درصد (ضرب در 100)
        rel_pct = tx.pnl_relative * 100
        
        # فرمت‌دهی رشته‌ای برای نمایش دقیق‌تر اعداد کوچک
        if abs(rel_pct) < 0.01 and rel_pct != 0:
            rel_fmt = f"{rel_pct:.4f}%"
        else:
            rel_fmt = f"{rel_pct:.2f}%"
            
        data.append({
            'fund_name': tx.fund_name,
            'stock_name': tx.stock_name,
            'change_date': tx.change_date,
            'change_type': tx.change_type,
            'change_shares': tx.change_shares,
            'price_at_change': tx.price_at_change,
            'change_value': tx.change_value / 1_000_000,
            'net_m': tx.pnl_absolute / 1_000_000,
            'pnl_relative_pct_fmt': rel_fmt,
            'rel_color': get_color_for_pnl(rel_pct)
        })
    return data

# ==========================
# EXPORT DATA LOGIC
# ==========================
def export_data(request, data_type):
    run = get_latest_run()
    if not run: return HttpResponse("No data available", status=404)
    
    buffer = io.BytesIO()
    
    # 1. Export ALL
    if data_type == 'all':
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            pd.DataFrame(list(FundRanking.objects.filter(run=run).values())).to_excel(writer, sheet_name='Rankings', index=False)
            pd.DataFrame(list(Transaction.objects.filter(run=run).values())).to_excel(writer, sheet_name='Transactions', index=False)
            pd.DataFrame(list(AdvancedMetric.objects.filter(run=run).values())).to_excel(writer, sheet_name='Advanced_Metrics', index=False)
            pd.DataFrame(list(HHISeries.objects.filter(run=run).values())).to_excel(writer, sheet_name='HHI_Series', index=False)
            pd.DataFrame(list(ImitationEdge.objects.filter(run=run).values())).to_excel(writer, sheet_name='Network_Edges', index=False)
        filename = f"FundBoard_Full_{run.created_at.date()}.xlsx"

    # 2. Specific Pages
    else:
        df = pd.DataFrame()
        filename = f"{data_type}_export.xlsx"
        
        if data_type == 'rankings':
            qs = FundRanking.objects.filter(run=run)
            df = pd.DataFrame(list(qs.values('fund_name', 'total_decisions', 'win_rate', 'net_performance', 'total_rel_return')))
            
        elif data_type == 'fund_detail':
            fund_name = request.GET.get('fund')
            qs = Transaction.objects.filter(run=run, fund_name=fund_name)
            df = pd.DataFrame(list(qs.values()))
            filename = f"Fund_{fund_name}.xlsx"
            
        elif data_type == 'turnover':
            df = pd.DataFrame(list(AdvancedMetric.objects.filter(run=run).values('fund_name', 'turnover_rate')))
        elif data_type == 'hhi':
            df = pd.DataFrame(list(HHISeries.objects.filter(run=run).values()))
        elif data_type == 'leader':
            df = pd.DataFrame(list(AdvancedMetric.objects.filter(run=run).order_by('-leader_score').values('fund_name', 'leader_score')))
        elif data_type == 'shaky_hands':
            df = pd.DataFrame(list(AdvancedMetric.objects.filter(run=run).order_by('-shaky_hand_score').values('fund_name', 'shaky_hand_score', 'missed_gains')))
        elif data_type == 'similarity':
            df = pd.DataFrame(list(SimilarityScore.objects.filter(run=run).order_by('-score').values()))
        elif data_type == 'best_decisions':
            qs = Transaction.objects.filter(run=run).filter(pnl_absolute__gt=0).order_by('-pnl_absolute')
            df = pd.DataFrame(list(qs.values()))
        elif data_type == 'worst_decisions':
            qs = Transaction.objects.filter(run=run).filter(pnl_absolute__lt=0).order_by('pnl_absolute')
            df = pd.DataFrame(list(qs.values()))

        with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
            df.to_excel(writer, index=False)

    buffer.seek(0)
    response = HttpResponse(buffer, content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    return response

# --- 1. Home Page ---
def home(request):
    run = get_latest_run()
    if not run: return render(request, 'analysis/error.html', {'message': 'داده‌ای یافت نشد.'})

    qs = Transaction.objects.filter(run=run)
    qs = apply_global_filters(qs, request)
    
    # KPIs
    total_pnl = qs.aggregate(Sum('pnl_absolute'))['pnl_absolute__sum'] or 0
    total_vol = qs.aggregate(Sum('change_value'))['change_value__sum'] or 0
    total_count = qs.count()
    avg_win = FundRanking.objects.filter(run=run).exclude(fund_name='Grand Total').aggregate(Avg('win_rate'))['win_rate__avg'] or 0

    # --- Chart 1: Combo Chart (Volume + Count) ---
    df = pd.DataFrame(list(qs.values('change_date', 'pnl_absolute', 'change_type', 'change_value')))
    chart_combo, chart_pnl = "داده‌ای نیست", "داده‌ای نیست"
    
    if not df.empty:
        # تجمیع حجم معاملات بر اساس تاریخ و نوع
        daily_stats = df.groupby(['change_date', 'change_type']).agg({'change_value': 'sum'}).reset_index()
        daily_stats['vol_m'] = daily_stats['change_value'] / 1_000_000
        
        # شمارش تعداد کل معاملات در هر روز
        daily_count = df.groupby('change_date').size().reset_index(name='total_count')
        
        fig_combo = go.Figure()
        
        # میله‌ها: حجم خرید
        buys = daily_stats[daily_stats['change_type'] == 'Buy']
        fig_combo.add_trace(go.Bar(
            x=buys['change_date'], y=buys['vol_m'], name='حجم خرید (M)', 
            marker_color='#10b981', yaxis='y1'
        ))
        
        # میله‌ها: حجم فروش
        sells = daily_stats[daily_stats['change_type'] == 'Sell']
        fig_combo.add_trace(go.Bar(
            x=sells['change_date'], y=sells['vol_m'], name='حجم فروش (M)', 
            marker_color='#ef4444', yaxis='y1'
        ))
        
        # خط‌چین: تعداد معاملات
        fig_combo.add_trace(go.Scatter(
            x=daily_count['change_date'], y=daily_count['total_count'], name='تعداد معاملات', 
            mode='lines+markers', line=dict(color='#3b82f6', width=3, dash='dot'), yaxis='y2'
        ))
        
        fig_combo.update_layout(
            title="ترکیب حجم و تعداد معاملات",
            paper_bgcolor='rgba(0,0,0,0)', font_family="Vazirmatn",
            yaxis=dict(title="حجم (میلیون ریال)", side="right", showgrid=False),
            yaxis2=dict(title="تعداد", side="left", overlaying="y", showgrid=True),
            legend=dict(orientation="h", y=1.1), 
            barmode='group'
        )
        fig_combo.update_xaxes(type='category')
        chart_combo = fig_combo.to_html(full_html=False, include_plotlyjs='cdn', config={'displayModeBar': False})
        
        # --- Chart 2: Total PnL Trend ---
        daily_pnl = df.groupby('change_date')['pnl_absolute'].sum().reset_index()
        daily_pnl['pnl_m'] = daily_pnl['pnl_absolute'] / 1_000_000
        daily_pnl['color'] = daily_pnl['pnl_m'].apply(lambda x: '#10b981' if x > 0 else '#ef4444')
        
        fig_pnl = px.bar(daily_pnl, x='change_date', y='pnl_m', title="برآیند سود/زیان محقق شده")
        fig_pnl.update_traces(marker_color=daily_pnl['color'])
        fig_pnl.update_layout(paper_bgcolor='rgba(0,0,0,0)', font_family="Vazirmatn")
        fig_pnl.update_xaxes(type='category')
        chart_pnl = fig_pnl.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})

    # --- Charts 3 & 4: Ranking Funds by PnL ---
    fund_stats = qs.values('fund_name').annotate(total_net=Sum('pnl_absolute')).order_by('-total_net')
    
    best_funds = pd.DataFrame(list(fund_stats[:10]))
    worst_funds = pd.DataFrame(list(fund_stats.reverse()[:10]))
    
    chart_best, chart_worst = "", ""
    if not best_funds.empty:
        best_funds['net_m'] = best_funds['total_net'] / 1_000_000
        fig = px.bar(best_funds, x='fund_name', y='net_m', title="۱۰ صندوق پرسودترین (کل دوره)", 
                     color_discrete_sequence=['#10b981'])
        fig.update_layout(paper_bgcolor='rgba(0,0,0,0)', font_family="Vazirmatn")
        chart_best = fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})
        
    if not worst_funds.empty:
        worst_funds['net_m'] = worst_funds['total_net'] / 1_000_000
        fig = px.bar(worst_funds, x='fund_name', y='net_m', title="۱۰ صندوق پرزیان‌ترین (کل دوره)",
                     color_discrete_sequence=['#ef4444'])
        fig.update_layout(paper_bgcolor='rgba(0,0,0,0)', font_family="Vazirmatn")
        chart_worst = fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})

    # --- Tables: Top/Bottom 15 Decisions (Global) ---
    top_15_tx = prepare_transactions_data(qs.order_by('-pnl_absolute')[:15])
    bot_15_tx = prepare_transactions_data(qs.order_by('pnl_absolute')[:15])

    context = get_common_context('نمای کلی بازار', request, export_type='all')
    context.update({
        'total_pnl': f"{total_pnl/1e6:,.0f}",
        'total_vol': f"{total_vol/1e6:,.0f}",
        'total_count': f"{total_count:,}",
        'avg_win': f"{avg_win:.1f}",
        'chart_combo': chart_combo, 
        'chart_pnl': chart_pnl,
        'chart_best_funds': chart_best,
        'chart_worst_funds': chart_worst,
        'top_15_tx': top_15_tx,
        'bot_15_tx': bot_15_tx,
    })
    return render(request, 'analysis/home.html', context)


# --- 2. Rankings ---
def rankings_view(request):
    run = get_latest_run()
    if not run: return render(request, 'analysis/error.html')
    
    qs = FundRanking.objects.filter(run=run)
    rank_qs = apply_global_filters(rank_qs, request)
    
    data = []
    for r in qs:
        # میانگین سود نسبی (total_rel_return در مدل جمع کل است، پس تقسیم بر تعداد می‌کنیم تا میانگین هر تصمیم بدست آید)
        avg_rel = (r.total_rel_return / r.total_decisions * 100) if r.total_decisions > 0 else 0
        data.append({
            'fund_name': r.fund_name,
            'total_decisions': r.total_decisions,
            'win_rate': r.win_rate,
            'net_performance': r.net_performance / 1_000_000,
            'avg_rel_return': avg_rel,
        })
    
    df = pd.DataFrame(data)
    chart = ""
    
    if not df.empty:
        df = df.sort_values('win_rate', ascending=False)
        
        fig = px.scatter(df, x='avg_rel_return', y='win_rate', 
                         size='total_decisions', color='net_performance',
                         color_continuous_scale='RdYlGn', hover_name='fund_name',
                         labels={'avg_rel_return': 'میانگین بازدهی نسبی (%)', 'win_rate': 'نرخ موفقیت (%)'},
                         title="نقشه مهارت مدیران (دقت vs بازدهی)")
        fig.add_vline(x=0, line_dash="dash", line_color="gray")
        fig.add_hline(y=50, line_dash="dash", line_color="gray")
        fig.update_layout(paper_bgcolor='white', font_family="Vazirmatn", height=550)
        chart = fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})

    context = get_common_context('رتبه‌بندی عملکرد', request, export_type='rankings')
    context.update({'chart': chart, 'ranks': df.to_dict('records')})
    return render(request, 'analysis/ranking.html', context)

# --- 3. Best Decisions ---
def best_decisions_view(request):
    run = get_latest_run()
    txs = Transaction.objects.filter(run=run)
    txs = apply_global_filters(txs, request)
    
    best_buys = prepare_transactions_data(txs.filter(change_type='Buy').order_by('-pnl_absolute')[:40])
    best_sells = prepare_transactions_data(txs.filter(change_type='Sell').order_by('-pnl_absolute')[:40])
    
    # Charts
    df_chart = pd.DataFrame(best_buys + best_sells)
    chart_timeline, chart_funds = "", ""
    if not df_chart.empty:
        fig1 = px.scatter(df_chart, x='change_date', y='net_m', color='change_type',
                          size='change_value', hover_name='fund_name', title="پراکندگی زمانی",
                          color_discrete_map={'Buy': '#10b981', 'Sell': '#ef4444'})
        fig1.update_xaxes(type='category')
        fig1.update_layout(paper_bgcolor='white', font_family="Vazirmatn")
        chart_timeline = fig1.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})
        
        counts = df_chart['fund_name'].value_counts().reset_index()
        counts.columns = ['fund_name', 'count']
        fig2 = px.bar(counts.head(10), x='count', y='fund_name', orientation='h', title="صندوق‌های برتر",
                      color='count', color_continuous_scale='Viridis')
        fig2.update_layout(paper_bgcolor='white', font_family="Vazirmatn", yaxis={'categoryorder':'total ascending'})
        chart_funds = fig2.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})

    context = get_common_context('بهترین تصمیمات', request, export_type='best_decisions')
    context.update({'best_buys': best_buys, 'best_sells': best_sells, 'chart_timeline': chart_timeline, 'chart_funds': chart_funds})
    return render(request, 'analysis/best_decisions.html', context)

# --- 4. Worst Decisions ---
def worst_decisions_view(request):
    run = get_latest_run()
    txs = Transaction.objects.filter(run=run)
    txs = apply_global_filters(txs, request)
    
    worst_buys = prepare_transactions_data(txs.filter(change_type='Buy').order_by('pnl_absolute')[:40])
    worst_sells = prepare_transactions_data(txs.filter(change_type='Sell').order_by('pnl_absolute')[:40])
    
    df_chart = pd.DataFrame(worst_buys + worst_sells)
    chart_timeline, chart_funds = "", ""
    if not df_chart.empty:
        fig1 = px.scatter(df_chart, x='change_date', y='net_m', color='change_type',
                          size='change_value', hover_name='fund_name', title="پراکندگی زمانی",
                          color_discrete_map={'Buy': '#10b981', 'Sell': '#ef4444'})
        fig1.update_xaxes(type='category')
        fig1.update_layout(paper_bgcolor='white', font_family="Vazirmatn")
        chart_timeline = fig1.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})
        
        counts = df_chart['fund_name'].value_counts().reset_index()
        counts.columns = ['fund_name', 'count']
        fig2 = px.bar(counts.head(10), x='count', y='fund_name', orientation='h', title="صندوق‌های پرخطا",
                      color='count', color_continuous_scale='Reds')
        fig2.update_layout(paper_bgcolor='white', font_family="Vazirmatn", yaxis={'categoryorder':'total ascending'})
        chart_funds = fig2.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})

    context = get_common_context('بدترین تصمیمات', request, export_type='worst_decisions')
    context.update({'worst_buys': worst_buys, 'worst_sells': worst_sells, 'chart_timeline': chart_timeline, 'chart_funds': chart_funds})
    return render(request, 'analysis/worst_decisions.html', context)

# --- 5. Fund Detail ---
def fund_detail_view(request):
    run = get_latest_run()
    if not run: return render(request, 'analysis/error.html')
    # Filter the list of available funds based on selected types
    funds_qs = Transaction.objects.filter(run=run)
    funds_qs = apply_global_filters(funds_qs, request) 
    all_funds = funds_qs.values_list('fund_name', flat=True).distinct().order_by('fund_name')
    selected_fund = request.GET.get('fund')
    if not selected_fund and all_funds: selected_fund = all_funds[0]
    
    if not selected_fund: return render(request, 'analysis/error.html', {'message': 'صندوقی یافت نشد.'})

    fund_txs = Transaction.objects.filter(run=run, fund_name=selected_fund)
    
    # Filters
    if request.GET.get('stock'): fund_txs = fund_txs.filter(stock_name__icontains=request.GET.get('stock'))
    if request.GET.get('type') and request.GET.get('type') != 'All': fund_txs = fund_txs.filter(change_type=request.GET.get('type'))
    if request.GET.get('date_min'): fund_txs = fund_txs.filter(change_date__gte=request.GET.get('date_min'))
    if request.GET.get('date_max'): fund_txs = fund_txs.filter(change_date__lte=request.GET.get('date_max'))
    
    # Sort
    sort = request.GET.get('sort', '-change_date')
    if sort == 'pnl_desc': fund_txs = fund_txs.order_by('-pnl_absolute')
    elif sort == 'pnl_asc': fund_txs = fund_txs.order_by('pnl_absolute')
    elif sort == 'rel_desc': fund_txs = fund_txs.order_by('-pnl_relative')
    else: fund_txs = fund_txs.order_by('-change_date')
    
    transactions_data = prepare_transactions_data(fund_txs)
    df = pd.DataFrame(list(fund_txs.values()))
    
    context = get_common_context(f'کارنامه: {selected_fund}', request, export_type='fund_detail', export_params=f"?fund={selected_fund}")
    context.update({'all_funds': all_funds, 'selected_fund': selected_fund, 
                    'f_stock': request.GET.get('stock',''), 'f_type': request.GET.get('type','All'), 
                    'f_dmin': request.GET.get('date_min',''), 'f_dmax': request.GET.get('date_max','')})
    
    if df.empty:
        context['no_data'] = True
        return render(request, 'analysis/fund_detail.html', context)
        
    df['net_m'] = df['pnl_absolute'] / 1_000_000
    total_pnl = df['net_m'].sum()
    win_rate = (len(df[df['net_m'] > 0]) / len(df) * 100) if len(df) > 0 else 0
    market_avg_win = FundRanking.objects.filter(run=run).exclude(fund_name='Grand Total').aggregate(Avg('win_rate'))['win_rate__avg'] or 0
    
    # Charts
    df['status'] = df['net_m'].apply(lambda x: 'Profit' if x > 0 else 'Loss')
    fig1 = px.scatter(df, x='change_date', y='net_m', size='change_value', color='status', 
                      symbol='change_type', color_discrete_map={'Profit': '#10b981', 'Loss': '#ef4444'}, 
                      symbol_map={'Buy': 'circle', 'Sell': 'square'}, title=f"رفتار معاملاتی {selected_fund}")
    fig1.add_hline(y=0, line_dash="dash"); fig1.update_xaxes(type='category'); fig1.update_layout(paper_bgcolor='white', font_family="Vazirmatn", height=450)
    
    df['month'] = df['change_date'].astype(str).str[4:6]
    monthly = df.groupby('month')['net_m'].sum().reset_index()
    fig2 = px.bar(monthly, x='month', y='net_m', title="عملکرد ماهانه")
    fig2.update_traces(marker_color=monthly['net_m'].apply(lambda x: '#10b981' if x>0 else '#ef4444'))
    fig2.update_layout(paper_bgcolor='white', font_family="Vazirmatn", height=300)
    
    top_3 = df.nlargest(3, 'net_m')[['stock_name', 'change_date', 'net_m']].to_dict('records')
    bot_3 = df.nsmallest(3, 'net_m')[['stock_name', 'change_date', 'net_m']].to_dict('records')
    
    context.update({
        'transactions': transactions_data,
        'fund_win_rate': win_rate, 'fund_total_pnl': total_pnl, 'market_avg_win': market_avg_win, 'win_rate_diff': win_rate - market_avg_win,
        'chart_bubble': fig1.to_html(full_html=False, include_plotlyjs='cdn', config={'displayModeBar': False}),
        'chart_heat': fig2.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False}),
        'top_3': top_3, 'bot_3': bot_3,
    })
    return render(request, 'analysis/fund_detail.html', context)

# --- 6. Other Advanced AI Views ---
def turnover_view(request):
    run = get_latest_run()
    adv_qs = AdvancedMetric.objects.filter(run=run)
    rank_qs = FundRanking.objects.filter(run=run)
    rank_qs = apply_global_filters(rank_qs, request)
    adv_qs = apply_global_filters(adv_qs, request)

    
    df_adv = pd.DataFrame(list(adv_qs.values()))
    df_rank = pd.DataFrame(list(rank_qs.values('fund_name', 'net_performance')))
    
    if df_adv.empty or df_rank.empty: return render(request, 'analysis/error.html')
    
    merged = pd.merge(df_adv, df_rank, on='fund_name')
    merged['net_m'] = merged['net_performance'] / 1e6
    merged['size'] = merged['net_m'].abs()
    
    selected_funds = request.GET.getlist('funds')
    if selected_funds: merged = merged[merged['fund_name'].isin(selected_funds)]

    fig = px.scatter(merged, x='turnover_rate', y='net_m', size='size', color='fund_name',
                     title="رابطه نرخ گردش و سودآوری")
    fig.add_hline(y=0, line_dash="dot", line_color="red")
    fig.update_layout(paper_bgcolor='white', font_family="Vazirmatn")
    
    context = get_common_context('استراتژی گردش', request, export_type='turnover')
    context.update({
        'chart': fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False}),
        'table_data': merged[['fund_name', 'turnover_rate', 'net_m']].to_dict('records'),
        'all_funds': sorted(list(set(df_adv['fund_name']))),
        'guide': {'goal': 'تشخیص نوسان‌گیری', 'method': 'Turnover Rate', 'importance': 'کشف Churning'}
    })
    return render(request, 'analysis/turnover.html', context)

def hhi_view(request):
    run = get_latest_run()
    qs = HHISeries.objects.filter(run=run)
    qs = apply_global_filters(qs, request, 'fund_name')
    df = pd.DataFrame(list(qs.values()))
    selected_funds = request.GET.getlist('funds')
    if selected_funds and not df.empty: df = df[df['fund_name'].isin(selected_funds)]
    
    chart = ""
    avg_hhi = []
    if not df.empty:
        fig = px.line(df, x='date', y='hhi_value', color='fund_name', title="روند تمرکز")
        fig.update_xaxes(type='category')
        fig.update_layout(paper_bgcolor='white', font_family="Vazirmatn")
        chart = fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})
        avg_hhi = df.groupby('fund_name')['hhi_value'].mean().reset_index().to_dict('records')

    context = get_common_context('تحلیل تمرکز (HHI)', request, export_type='hhi')
    context.update({
        'chart': chart, 'table_data': avg_hhi,
        'all_funds': sorted(list(set(df['fund_name']))) if not df.empty else [],
        'guide': {'goal': 'سنجش ریسک تمرکز', 'method': 'HHI', 'importance': 'عدم تمرکز '}
    })
    return render(request, 'analysis/hhi.html', context)

def leader_view(request):
    run = get_latest_run()
    edges_qs = ImitationEdge.objects.filter(run=run).exclude(source_fund='Grand Total')
    G = nx.DiGraph()
    for e in edges_qs: G.add_edge(e.source_fund, e.target_fund, weight=e.weight)
    
    pos = nx.circular_layout(G)
    edge_x, edge_y = [], []
    for edge in G.edges():
        if edge[0] in pos and edge[1] in pos:
            x0, y0 = pos[edge[0]]; x1, y1 = pos[edge[1]]
            edge_x.extend([x0, x1, None]); edge_y.extend([y0, y1, None])
    
    node_x, node_y, node_text, node_size = [], [], [], []
    for node in G.nodes():
        if node in pos:
            x, y = pos[node]; node_x.append(x); node_y.append(y); node_text.append(node); node_size.append(10 + G.degree(node)*2)
            
    fig = go.Figure(data=[go.Scatter(x=edge_x, y=edge_y, line=dict(width=0.5, color='#888'), hoverinfo='none', mode='lines'),
                          go.Scatter(x=node_x, y=node_y, mode='markers+text', text=node_text, marker=dict(size=node_size, color=node_size, colorscale='Viridis'))],
                    layout=go.Layout(showlegend=False, margin=dict(b=0,l=0,r=0,t=0)))
    fig.update_layout(paper_bgcolor='white', font_family="Vazirmatn")
    
    scores = AdvancedMetric.objects.filter(run=run).exclude(fund_name='Grand Total').order_by('-leader_score').values('fund_name', 'leader_score')[:20]
    
    context = get_common_context('شبکه تقلید', request, export_type='leader')
    context.update({'chart': fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False}), 'table_data': list(scores), 'guide': {'goal': 'شناسایی رهبران', 'method': 'گراف تاخیر', 'importance': 'کشف تبانی'}})
    return render(request, 'analysis/leader.html', context)

def shaky_view(request):
    run = get_latest_run()
    qs = AdvancedMetric.objects.filter(run=run)
    qs = apply_global_filters(qs, request)
    df = pd.DataFrame(list(qs.values()))
    chart, data = "", []
    if not df.empty:
        df['missed_m'] = df['missed_gains'] / 1e6; df = df[df['missed_m'] > 0]
        fig = px.scatter(df, x='shaky_hand_score', y='missed_m', size='missed_m', color='shaky_hand_score', color_continuous_scale='Reds', hover_name='fund_name')
        fig.update_layout(paper_bgcolor='white', font_family="Vazirmatn")
        chart = fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})
        data = df.sort_values('missed_m', ascending=False).to_dict('records')
    context = get_common_context('دست‌های لرزان', request, export_type='shaky_hands')
    context.update({'chart': chart, 'table_data': data, 'guide': {'goal': 'کیفیت خروج', 'method': 'بازدهی پس از فروش', 'importance': 'زیان‌گریزی'}})
    return render(request, 'analysis/shaky.html', context)

def similarity_view(request):
    run = get_latest_run(); sims = SimilarityScore.objects.filter(run=run).exclude(fund_a='Grand Total')
    df = pd.DataFrame(list(sims.values())); chart, top_pairs = "", []
    if not df.empty:
        fig = px.density_heatmap(df, x='fund_a', y='fund_b', z='score', title="نقشه حرارتی")
        fig.update_layout(paper_bgcolor='white', font_family="Vazirmatn")
        chart = fig.to_html(full_html=False, include_plotlyjs=False, config={'displayModeBar': False})
        top_pairs = df.nlargest(50, 'score').to_dict('records')
    context = get_common_context('شباهت رفتاری', request, export_type='similarity')
    context.update({'chart': chart, 'table_data': top_pairs, 'guide': {'goal': 'کپی‌برداری', 'method': 'ژاکارد', 'importance': 'مدیریت پنهان'}})
    return render(request, 'analysis/similarity.html', context)

def top_bottom_view(request):
    # This view is maintained for compatibility but redirects to best_decisions if accessed directly
    return best_decisions_view(request)

def all_transactions_view(request):
    run = get_latest_run()
    qs = Transaction.objects.filter(run=run)
    qs = apply_global_filters(qs, request)
    if not run: return render(request, 'analysis/error.html')
    
    # لیست تمام صندوق‌ها برای فیلتر
    all_funds = Transaction.objects.filter(run=run).values_list('fund_name', flat=True).distinct().order_by('fund_name')
    
    # کوئری پایه
    txs = Transaction.objects.filter(run=run)
    txs = apply_global_filters(txs, request, 'fund_name')
    
    # --- اعمال فیلترها ---
    f_fund = request.GET.get('fund')
    f_stock = request.GET.get('stock')
    f_type = request.GET.get('type')
    d_min = request.GET.get('date_min')
    d_max = request.GET.get('date_max')
    
    if f_fund and f_fund != 'All':
        txs = txs.filter(fund_name=f_fund)
    if f_stock:
        txs = txs.filter(stock_name__icontains=f_stock)
    if f_type and f_type != 'All':
        txs = txs.filter(change_type=f_type)
    if d_min:
        txs = txs.filter(change_date__gte=d_min)
    if d_max:
        txs = txs.filter(change_date__lte=d_max)
        
    # --- اعمال مرتب‌سازی (Sort) ---
    sort_by = request.GET.get('sort', '-change_date') # پیش‌فرض: جدیدترین
    
    if sort_by == 'rel_desc': # بهترین بازدهی نسبی
        txs = txs.order_by('-pnl_relative')
    elif sort_by == 'rel_asc': # بدترین بازدهی نسبی
        txs = txs.order_by('pnl_relative')
    elif sort_by == 'abs_desc': # بیشترین سود مطلق
        txs = txs.order_by('-pnl_absolute')
    elif sort_by == 'abs_asc': # بیشترین زیان مطلق
        txs = txs.order_by('pnl_absolute')
    else:
        txs = txs.order_by('-change_date')
    
    # محدود کردن تعداد نمایش برای جلوگیری از کندی (مثلاً ۲۰۰۰ تا)
    # اگر فیلتر خاصی نباشد، نمایش همه داده‌ها ممکن است صفحه را سنگین کند
    record_count = txs.count()
    txs = txs[:2000] 
    
    transactions_data = prepare_transactions_data(txs)
    

    
    # Pass export_type='all_transactions' but note it exports EVERYTHING in current logic
    context = get_common_context('فهرست جامع معاملات', request, export_type='all_transactions')
    context.update({'transactions': transactions_data, 'all_funds': all_funds, 'record_count': record_count, 'f_fund': f_fund or 'All', 'f_stock': f_stock or '', 'f_type': f_type or 'All', 'f_dmin': d_min or '', 'f_dmax': d_max or '', 'current_sort': sort_by})
    return render(request, 'analysis/all_transactions.html', context)