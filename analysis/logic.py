import pandas as pd
import numpy as np
import networkx as nx

# ضریب تبدیل میلیون ریال به ریال
MILLION_TO_RIAL = 1_000_000

def load_and_process_data(prices_path, portfolio_path):
    """
    اجرای تمام محاسبات: بارگذاری فایل‌ها، شناسایی تغییرات و محاسبه سود/زیان
    """
    # 1. بارگذاری قیمت‌ها
    prices_df = pd.read_excel(prices_path, sheet_name='Sheet1', engine='openpyxl')
    prices_df = prices_df.set_index('Stock').replace(['#N/A', '#VALUE!'], np.nan).fillna(0)

    # استخراج تمام تاریخ‌های موجود
    xls = pd.ExcelFile(portfolio_path, engine='openpyxl')
    dates = [sheet for sheet in xls.sheet_names if sheet.isdigit()] 
    dates.sort()

    # 2. محاسبه ارزش کل صندوق‌ها (برای محاسبات نسبی)
    # این دیکشنری ارزش کل دارایی هر صندوق را در هر تاریخ نگه می‌دارد
    total_fund_values = {}
    for date in dates:
        try:
            val_df = pd.read_excel(portfolio_path, sheet_name=date, engine='openpyxl')
            if 'Row Labels' not in val_df.columns:
                val_df = val_df.rename(columns={val_df.columns[0]: 'Row Labels'})
            
            val_df = val_df.set_index('Row Labels').fillna(0)
            
            # حذف گرند توتال از محاسبات ارزش، اما بعدا در تراکنش‌ها ممکن است فیلتر شود
            if 'Grand Total' in val_df.index:
                val_df = val_df.drop(index='Grand Total')
            
            for fund in val_df.columns:
                total_val = val_df[fund].sum() * MILLION_TO_RIAL
                if fund not in total_fund_values: 
                    total_fund_values[fund] = {}
                total_fund_values[fund][date] = total_val
        except Exception as e:
            print(f"Warning in fund value calc for {date}: {e}")
            continue

    # 3. شناسایی تغییرات
    results = []
    
    for i in range(len(dates) - 1):
        curr_date, next_date = dates[i], dates[i + 1]
        
        try:
            curr_df = pd.read_excel(portfolio_path, sheet_name=curr_date, engine='openpyxl').set_index('Row Labels').fillna(0)
            next_df = pd.read_excel(portfolio_path, sheet_name=next_date, engine='openpyxl').set_index('Row Labels').fillna(0)
            
            for df_tmp in [curr_df, next_df]:
                if 'Grand Total' in df_tmp.index: df_tmp.drop(index='Grand Total', inplace=True)
            
            all_stocks = curr_df.index.union(next_df.index)
            all_funds = curr_df.columns.union(next_df.columns)
            
            curr_df = curr_df.reindex(index=all_stocks, columns=all_funds, fill_value=0)
            next_df = next_df.reindex(index=all_stocks, columns=all_funds, fill_value=0)

            if curr_date not in prices_df.columns or next_date not in prices_df.columns:
                continue

            for fund in all_funds:
                for stock in all_stocks:
                    curr_val = float(curr_df.loc[stock, fund]) * MILLION_TO_RIAL
                    next_val = float(next_df.loc[stock, fund]) * MILLION_TO_RIAL
                    
                    if stock not in prices_df.index: continue
                    
                    curr_price = float(prices_df.loc[stock, curr_date])
                    next_price = float(prices_df.loc[stock, next_date])
                    
                    curr_shares = round(curr_val / curr_price) if curr_price > 0 else 0
                    next_shares = round(next_val / next_price) if next_price > 0 else 0
                    
                    if curr_shares != next_shares:
                        change_vol = next_shares - curr_shares
                        change_type = 'Buy' if change_vol > 0 else 'Sell'
                        change_shares = abs(change_vol)
                        change_value = change_shares * curr_price
                        
                        # محاسبه بازدهی آینده
                        date_idx = dates.index(next_date)
                        future_returns = []
                        for j in range(1, min(4, len(dates) - date_idx)):
                            fut_date = dates[date_idx + j]
                            if fut_date in prices_df.columns:
                                fut_price = prices_df.loc[stock, fut_date]
                                if curr_price > 0 and fut_price > 0:
                                    future_returns.append((fut_price - curr_price) / curr_price)
                        
                        if future_returns:
                            cum_return = (1 + np.array(future_returns)).prod() - 1
                            pnl_abs = cum_return * change_value
                            
                            # محاسبه بازدهی نسبی: (سود مطلق) تقسیم بر (کل ارزش صندوق در آن تاریخ)
                            # این نشان می‌دهد این تصمیم چه درصدی از کل پرتفوی صندوق سود/زیان ساخته است
                            fund_tot = total_fund_values.get(fund, {}).get(next_date, 0)
                            if fund_tot > 0:
                                pnl_rel = pnl_abs / fund_tot
                            else:
                                pnl_rel = 0
                            
                            results.append({
                                'Fund': fund, 'Stock': stock, 'Change_Date': next_date,
                                'Change_Type': change_type, 'Change_Shares': change_shares,
                                'Change_Value': change_value, 'Price_At_Change': curr_price,
                                'Cumulative_Return': cum_return,
                                'PnL_Impact_Absolute': pnl_abs,
                                'PnL_Impact_Relative': pnl_rel
                            })
        except Exception as e:
            print(f"Error processing {curr_date}: {e}")
            continue
            
    return pd.DataFrame(results), dates

def calculate_rankings(df):
    """محاسبه رتبه‌بندی صندوق‌ها"""
    stats = []
    if df.empty: return pd.DataFrame()

    for fund, group in df.groupby('Fund'):
        wins = len(group[group['PnL_Impact_Absolute'] > 0])
        total = len(group)
        profit = group[group['PnL_Impact_Absolute'] > 0]['PnL_Impact_Absolute'].sum()
        loss = group[group['PnL_Impact_Absolute'] < 0]['PnL_Impact_Absolute'].sum()
        
        # مجموع بازدهی نسبی (برای میانگین‌گیری در View)
        total_rel = group['PnL_Impact_Relative'].sum()
        
        stats.append({
            'Fund': fund,
            'Total_Decisions': total,
            'Win_Rate': (wins/total*100) if total else 0,
            'Net_Performance': profit - abs(loss),
            'PnL_Impact_Relative': total_rel # ذخیره مجموع نسبی برای مدل
        })
    return pd.DataFrame(stats).sort_values('Net_Performance', ascending=False)


def calculate_advanced_metrics(df, portfolio_path):
    """محاسبه شاخص‌های پیشرفته"""
    xls = pd.ExcelFile(portfolio_path, engine='openpyxl')
    dates = [sheet for sheet in xls.sheet_names if sheet.isdigit()]

    # 1. HHI
    fund_avg_values = {}
    fund_concentrations = []

    for date in dates:
        try:
            p_df = pd.read_excel(portfolio_path, sheet_name=date, engine='openpyxl')
            if 'Row Labels' not in p_df.columns: p_df.rename(columns={p_df.columns[0]: 'Row Labels'}, inplace=True)
            p_df = p_df.set_index('Row Labels').fillna(0)
            # Grand Total را نگه می‌داریم

            for fund in p_df.columns:
                assets = p_df[fund].values
                total_val = np.sum(assets)
                if total_val > 0:
                    weights = assets / total_val
                    hhi = np.sum(weights ** 2) * 10000
                    fund_concentrations.append({'Fund': fund, 'Date': date, 'HHI': hhi})

                    if fund not in fund_avg_values: fund_avg_values[fund] = []
                    fund_avg_values[fund].append(total_val * MILLION_TO_RIAL)
        except:
            continue

    hhi_df = pd.DataFrame(fund_concentrations)
    avg_hhi = pd.DataFrame()
    if not hhi_df.empty:
        avg_hhi = hhi_df.groupby('Fund')['HHI'].mean().reset_index(name='Avg_HHI')

    # 2. Turnover
    turnover_stats = []
    if not df.empty:
        for fund, group in df.groupby('Fund'):
            total_trade_vol = group['Change_Value'].sum()
            avg_aum = np.mean(fund_avg_values.get(fund, [1]))
            turnover_rate = (total_trade_vol / avg_aum) if avg_aum > 0 else 0
            turnover_stats.append({'Fund': fund, 'Turnover_Rate': turnover_rate})

    turnover_df = pd.DataFrame(turnover_stats)

    # 3. Leader
    leader_scores = {}
    if not df.empty:
        leader_scores = {f: 0 for f in df['Fund'].unique()}
        for stock, stock_group in df[df['Change_Type'] == 'Buy'].groupby('Stock'):
            sorted_trades = stock_group.sort_values('Change_Date')
            if not sorted_trades.empty:
                first_mover = sorted_trades.iloc[0]['Fund']
                if first_mover != 'Grand Total':  # Grand Total نمی‌تواند لیدر باشد
                    leader_scores[first_mover] = leader_scores.get(first_mover, 0) + 1

    leader_df = pd.DataFrame(list(leader_scores.items()), columns=['Fund', 'Leader_Score'])

    # 4. Shaky Hands
    shaky_stats = []
    if not df.empty:
        for fund, group in df[df['Change_Type'] == 'Sell'].groupby('Fund'):
            regret_exits = group[group['Cumulative_Return'] > 0]
            regret_ratio = len(regret_exits) / len(group) if len(group) > 0 else 0
            missed_profit = regret_exits['PnL_Impact_Absolute'].sum()

            shaky_stats.append({
                'Fund': fund,
                'Shaky_Hand_Score': regret_ratio * 100,
                'Missed_Gains': missed_profit
            })

    shaky_df = pd.DataFrame(shaky_stats)

    # Merge All
    final_stats = pd.DataFrame()
    for d in [avg_hhi, turnover_df, leader_df, shaky_df]:
        if not d.empty:
            if final_stats.empty:
                final_stats = d
            else:
                final_stats = pd.merge(final_stats, d, on='Fund', how='outer')

    final_stats = final_stats.fillna(0)
    return final_stats, hhi_df


def calculate_network_and_similarity(df):
    """محاسبه گراف و شباهت"""
    edges = []
    edge_counts = {}

    # برای گراف، Grand Total معنی ندارد
    valid_df = df[df['Fund'] != 'Grand Total']

    buys = valid_df[valid_df['Change_Type'] == 'Buy'].copy()
    buys = buys.sort_values('Change_Date')
    sorted_dates = sorted(buys['Change_Date'].unique())
    date_map = {d: i for i, d in enumerate(sorted_dates)}

    for stock, group in buys.groupby('Stock'):
        if len(group) < 2: continue
        group = group.copy()
        group['Time_Idx'] = group['Change_Date'].map(date_map)
        records = group[['Fund', 'Time_Idx']].values

        for i in range(len(records)):
            fund_a, time_a = records[i]
            for j in range(i + 1, len(records)):
                fund_b, time_b = records[j]
                if 0 < (time_b - time_a) <= 2:
                    if fund_a != fund_b:
                        key = (fund_a, fund_b)
                        edge_counts[key] = edge_counts.get(key, 0) + 1

    for (src, dst), weight in edge_counts.items():
        if weight > 1:
            edges.append({'source': src, 'target': dst, 'weight': weight})

    # Similarity
    similarity_scores = []
    fund_stocks = valid_df.groupby('Fund')['Stock'].apply(set).to_dict()
    funds = list(fund_stocks.keys())
    n = len(funds)

    for i in range(n):
        for j in range(i + 1, n):
            s1 = fund_stocks[funds[i]]
            s2 = fund_stocks[funds[j]]
            if not s1 or not s2:
                score = 0
            else:
                score = len(s1.intersection(s2)) / len(s1.union(s2))

            if score > 0:
                similarity_scores.append({'fund_a': funds[i], 'fund_b': funds[j], 'score': score})

    return edges, similarity_scores