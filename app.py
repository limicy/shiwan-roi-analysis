import streamlit as st 
import pandas as pd 
import numpy as np 
import io 
from datetime import datetime 

# 设置页面标题 
st.set_page_config(page_title="ROI 数据分析系统", layout="wide") 

st.title("📊 ROI 数据分析系统") 
st.markdown(""" 
这个工具可以帮助您分析 ROI 数据。请上传 **ROI 源数据 (CSV)** 和 **消耗金额数据 (CSV/Excel)**。 
""") 

# ========================================== 
# 辅助函数 
# ========================================== 
def clean_val(val): 
    """清洗数据：处理逗号、'--'、空格、特殊符号并转换为浮点数""" 
    if isinstance(val, str): 
        val = val.strip().replace(',', '').replace('--', '0').replace('¥', '').replace('$', '') 
        if val == '': 
            return 0.0 
    try: 
        return float(val) 
    except: 
        return 0.0 

def process_data(df_raw, consumption_df): 
    """处理数据并生成 Excel 文件内容""" 
    try: 
        # 1. 数据清洗 
        # 对除日期和维度列外的所有收入列进行清洗（假设前6列为非收入维度） 
        cols_to_clean = df_raw.columns[6:] 
        
        # 诊断信息：检查列数和收入列名
        if len(cols_to_clean) > 0:
            st.write(f"📊 检测到 {len(cols_to_clean)} 个收入列，起始列为：{cols_to_clean[0]}")
        else:
            st.error("❌ 错误：未检测到收入列，请检查 CSV 文件格式是否正确（是否包含前 6 列非收入维度）。")
            return None, None
            
        df_raw[cols_to_clean] = df_raw[cols_to_clean].map(clean_val) 
        
        # 准备消耗数据并统一日期格式 
        def robust_to_datetime(series):
            # 先尝试标准解析
            dt = pd.to_datetime(series, errors='coerce')
            # 如果全是 1970 或 NaT，可能是数字格式（如 20260202）
            if dt.dropna().empty or (dt.dropna().dt.year == 1970).all():
                # 尝试将数字转为字符串再解析
                dt = pd.to_datetime(series.astype(str), format='%Y%m%d', errors='coerce')
            return dt

        consumption_df['日期_dt'] = robust_to_datetime(consumption_df['日期']).dt.strftime('%Y-%m-%d') 
        
        # 转换原始数据日期格式（取第一列） 
        df_raw['日期_dt'] = robust_to_datetime(df_raw.iloc[:, 0]).dt.strftime('%Y-%m-%d') 
        
        # 诊断信息：检查是否有无法解析的日期
        if consumption_df['日期_dt'].isnull().any():
            st.warning(f"⚠️ 消耗数据中有 {consumption_df['日期_dt'].isnull().sum()} 行日期无法解析。原始值示例：{list(consumption_df['日期'].dropna().unique()[:3])}")
        if df_raw['日期_dt'].isnull().any():
            st.warning(f"⚠️ ROI 源数据中有 {df_raw['日期_dt'].isnull().sum()} 行日期无法解析。原始值示例：{list(df_raw.iloc[:, 0].dropna().unique()[:3])}")

        # 按日期汇总原始数据（防止同一天有多个渠道/广告位导致重复） 
        df_grouped = df_raw.groupby('日期_dt')[cols_to_clean].sum().reset_index() 
        df_final = pd.merge(consumption_df, df_grouped, on='日期_dt', how='left').fillna(0) 

        # 诊断信息：检查合并后的数据量
        matched_dates = df_final[df_final[cols_to_clean[0]] != 0].shape[0] if len(cols_to_clean) > 0 else 0
        if matched_dates == 0:
            st.error("❌ 匹配失败：两个文件的日期无法匹配！")
            st.write("--- 诊断详情 ---")
            st.write("1. 消耗数据原始值:", list(consumption_df['日期'].dropna().unique()[:3]))
            st.write("   解析后日期格式:", list(consumption_df['日期_dt'].dropna().unique()[:3]))
            st.write("2. ROI 源数据原始值:", list(df_raw.iloc[:, 0].dropna().unique()[:3]))
            st.write("   解析后日期格式:", list(df_raw['日期_dt'].dropna().unique()[:3]))
            st.info("💡 请检查消耗数据文件的【日期列】选择是否正确。")
        else:
            st.success(f"✅ 成功匹配 {matched_dates} 天的数据。")

        # 诊断信息：检查列数是否足够
        total_income_cols = len(cols_to_clean)
        if total_income_cols < 180:
            st.warning(f"⚠️ ROI 源数据中的收入列数不足（当前仅有 {total_income_cols} 列），程序可能无法正确计算 90 日数据。")
         
        # 计算累计消耗 
        df_final['累计消耗'] = df_final['每日消耗'].cumsum() 
        
        # 定义收入列的起始索引 
        # 索引说明: 0:日期, 1:每日消耗, 2:日期_dt, 3-92:广告收入, 93-182:内购收入 
        ad_start_idx = 3 
        iap_start_idx = 93 # 固定内购起始索引 
        
        # --- Sheet 1: 每日回收比-广告：内购 --- 
        sheet1_data = df_final[['日期', '累计消耗', '每日消耗']].copy() 
        for i in range(1, 91): 
            try: 
                ad_val = df_final.iloc[:, ad_start_idx + i - 1] 
                iap_val = df_final.iloc[:, iap_start_idx + i - 1] 
                sheet1_data[f'{i}日'] = np.where(iap_val != 0, ad_val / (iap_val / 0.6), 0) 
            except IndexError: 
                sheet1_data[f'{i}日'] = 0 # 数据不足90天时，填充0 
        
        # --- Sheet 2: 每日回收比广告内购加权汇总 --- 
        sheet2_data = pd.DataFrame({'日期': df_final['日期']}) 
        daily_cost = df_final['每日消耗'] 
        for m in range(1, 91): 
            try: 
                col = sheet1_data[f'{m}日'] 
                # 找最后一个非0值的行索引 
                last_valid = col.ne(0)[::-1].idxmax() if col.ne(0).any() else None 
                
                if last_valid is not None: 
                    # 分母 = 每日消耗累加到最后一个非0行 
                    denom = daily_cost.loc[:last_valid].sum() 
                    if denom != 0: 
                        sheet2_data[f'ROI{m}'] = (col * daily_cost) / denom 
                    else: 
                        sheet2_data[f'ROI{m}'] = 0 
                else: 
                    sheet2_data[f'ROI{m}'] = 0 
            except KeyError: # 如果某一日的列不存在 
                sheet2_data[f'ROI{m}'] = 0 
        
        # --- Sheet 3: 广告分成后+内购分成后回收 --- 
        sheet3_data = df_final[['日期', '累计消耗', '每日消耗']].copy() 
        for i in range(1, 91): 
            try: 
                ad_val = df_final.iloc[:, ad_start_idx + i - 1] 
                iap_val = df_final.iloc[:, iap_start_idx + i - 1] 
                sheet3_data[f'{i}日'] = ad_val + iap_val * 0.6 
            except IndexError: 
                sheet3_data[f'{i}日'] = 0 # 数据不足90天时，填充0 

        # --- Sheet 4: 加权内购后+广告roi --- 
        sheet4_data = pd.DataFrame({'日期': df_final['日期']}) 
        daily_cost = df_final['每日消耗'] 
        for m in range(1, 91): 
            try: 
                col = sheet3_data[f'{m}日'] 
                # 找最后一个非0 
                last_valid = col.ne(0)[::-1].idxmax() if col.ne(0).any() else None 
                if last_valid is not None: 
                    denom = daily_cost.loc[:last_valid].sum() 
                    if denom != 0: 
                        sheet4_data[f'ROI{m}'] = (col * daily_cost) / denom 
                    else: 
                        sheet4_data[f'ROI{m}'] = 0 
                else: 
                    sheet4_data[f'ROI{m}'] = 0 
            except KeyError: # 如果某一日的列不存在 
                sheet4_data[f'ROI{m}'] = 0 
        
        # --- Sheet 5: 汇总 --- 
        weighted_alg = ['加权算法'] + [sheet4_data[f'ROI{m}'].sum() for m in range(1, 91)] 

        # 均值测算：只计算非0均值 (按用户提供代码更新) 
        mean_calc = ['均值测算'] + [ 
            sheet3_data[f'{m}日'][sheet3_data[f'{m}日'] != 0].mean() 
            if (sheet3_data[f'{m}日'] != 0).any() 
            else 0 
            for m in range(1, 91) 
        ] 

        # 广告均值：只计算非0均值 
        ad_avg_values = [] 
        for m in range(1, 91): 
            try: 
                col_data = df_final.iloc[:, ad_start_idx + m - 1] 
                non_zero_data = col_data[col_data != 0] 
                ad_avg_values.append(non_zero_data.mean() if not non_zero_data.empty else 0) 
            except IndexError: 
                ad_avg_values.append(0) 
        ad_avg = ['广告'] + ad_avg_values 

        # 内购分成后均值：只计算非0均值 
        iap_avg_values = [] 
        for m in range(1, 91): 
            try: 
                col_data = df_final.iloc[:, iap_start_idx + m - 1] 
                non_zero_data = col_data[col_data != 0] 
                iap_avg_values.append(non_zero_data.mean() * 0.6 if not non_zero_data.empty else 0) 
            except IndexError: 
                iap_avg_values.append(0) 
        iap_avg = ['内购分成后'] + iap_avg_values 

        summary_df = pd.DataFrame([weighted_alg, mean_calc, ad_avg, iap_avg], 
                                  columns=['计算类型'] + [f'ROI{m}' for m in range(1, 91)]) 
        
        # --- 新需求 1: 算法定义说明 --- 
        instructions_data = { 
            "模块名称": [ 
                "算法定义说明", 
                "1. 每日回收比广告内购", 
                "2. 每日回收比广告内购加权汇总", 
                "3. 广告分成后+内购分成后回收", 
                "4. 加权内购后+广告roi", 
                "5. 汇总 - 加权算法", 
                "6. 汇总 - 均值测算", 
                "7. 汇总 - 广告/内购" 
            ], 
            "算法定义说明": [ 
                "本 Excel 表单各模块的计算逻辑及定义", 
                "计算每日广告收入相对于内购分成后收入的比例。用于观察广告回收的占比。", 
                "动态加权算法：分母为截止到该列最后一个有收入数据的日期为止的消耗总和。", 
                "计算该日期下的总实际回收金额（广告收入 + 内购分成后收入）。", 
                "动态加权算法：分母为截止到该列最后一个有收入数据的日期为止的消耗总和。", 
                "对 Sheet 4（加权内购后+广告roi）中的每一列 ROI 进行求和。", 
                "非零均值逻辑：只对该列中不为 0 的单元格计算平均值，排除无数据日期的干扰。", 
                "非零均值逻辑：分别计算广告和内购分成后的平均回收。" 
            ], 
            "计算举例": [ 
                "-", 
                "1日数据 = 广告收入 / (内购收入 / 0.6)", 
                "假设 6日 收入列有效数据到第25行结束。则分母 = 每日消耗前25行的总和。公式：(对应比值 * 该行消耗) / 动态分母", 
                "计算结果 = 广告收入 + (内购收入 * 0.6)", 
                "假设 6日 收入列有效数据到第25行结束。则分母 = 每日消耗前25行的总和。公式：(对应金额 * 该行消耗) / 动态分母", 
                "结果 = ROI(m) 列所有单元格之和", 
                "某列有10行数据，其中3行是0。则 结果 = 7个非零单元格的总和 / 7", 
                "结果 = 该列非零收入之和 / 非零天数" 
            ] 
        } 
        instructions_df = pd.DataFrame(instructions_data) 

        # 生成 Excel 文件 
        output = io.BytesIO() 
        with pd.ExcelWriter(output, engine='openpyxl') as writer: 
            instructions_df.to_excel(writer, sheet_name='算法定义说明', index=False) 
            sheet1_data.to_excel(writer, sheet_name='每日回收比广告内购', index=False) 
            sheet2_data.to_excel(writer, sheet_name='每日回收比广告内购加权汇总', index=False) 
            sheet3_data.to_excel(writer, sheet_name='广告分成后+内购分成后回收', index=False) 
            sheet4_data.to_excel(writer, sheet_name='加权内购后+广告roi', index=False) 
            summary_df.to_excel(writer, sheet_name='汇总', index=False) 
            # --- 新需求 2: 原始数据源 --- 
            df_raw.to_excel(writer, sheet_name='原始数据源', index=False) 
         
        return output.getvalue(), summary_df 
    except Exception as e: 
        st.error(f"处理数据时出错: {e}") 
        return None, None 

# ========================================== 
# UI 布局 
# ========================================== 
col1, col2 = st.columns(2) 

with col1: 
    st.subheader("1. 上传 ROI 源数据") 
    source_file = st.file_uploader("选择 ROI_Data.csv 文件", type=['csv']) 
    if source_file: 
        st.success("源数据已上传") 
        # 预览数据 
        source_file.seek(0) 
        df_preview = pd.read_csv(source_file, nrows=5) 
        st.write("源数据预览 (前5行):") 
        st.dataframe(df_preview, height=150) 

with col2: 
    st.subheader("2. 上传消耗金额数据") 
    consumption_file = st.file_uploader("选择消耗数据文件 (CSV/Excel)", type=['csv', 'xlsx']) 
    
    date_col = "日期" 
    spend_col = "每日消耗" 
    
    if consumption_file: 
        try: 
            consumption_file.seek(0) 
            if consumption_file.name.endswith('.csv'): 
                temp_df = pd.read_csv(consumption_file) 
            else: 
                temp_df = pd.read_excel(consumption_file) 
            
            st.write("消耗数据预览 (前5行):") 
            st.dataframe(temp_df.head(5), height=150) 
            
            cols = temp_df.columns.tolist() 
            
            st.write("请确认消耗数据的列名：") 
            c1, c2 = st.columns(2) 
            with c1: 
                default_date_idx = cols.index("日期") if "日期" in cols else 0 
                date_col = st.selectbox("日期列", options=cols, index=default_date_idx) 
            with c2: 
                default_spend_idx = cols.index("每日消耗") if "每日消耗" in cols else (1 if len(cols) > 1 else 0) 
                spend_col = st.selectbox("消耗金额列", options=cols, index=default_spend_idx) 
            
            st.success("消耗数据已上传") 
        except Exception as e: 
            st.error(f"读取消耗数据预览失败: {e}") 

st.divider() 

if source_file and consumption_file: 
    if st.button("🚀 开始分析并生成 Excel", type="primary"): 
        with st.spinner("正在处理数据，请稍候..."): 
            # 读取文件 
            try: 
                # 检查文件是否为空 
                if source_file.size == 0: 
                    st.error("源文件为空，请重新上传。") 
                    st.stop() 
                if consumption_file.size == 0: 
                    st.error("消耗文件为空，请重新上传。") 
                    st.stop() 
                
                source_file.seek(0) 
                df_raw = pd.read_csv(source_file) 
                
                consumption_file.seek(0) 
                if consumption_file.name.endswith('.csv'): 
                    consumption_df = pd.read_csv(consumption_file) 
                else: 
                    consumption_df = pd.read_excel(consumption_file) 
                
                # 重命名列以匹配后续逻辑 
                consumption_df = consumption_df.rename(columns={date_col: '日期', spend_col: '每日消耗'}) 
                # 确保消耗金额是数值型 
                consumption_df['每日消耗'] = consumption_df['每日消耗'].map(clean_val) 
                
                # 执行处理 
                excel_data, summary_df_result = process_data(df_raw, consumption_df) 
                
                if excel_data is not None: 
                    st.success("✨ 分析完成！") 
                    
                    # 预览汇总数据 
                    st.subheader("汇总数据预览") 
                    st.dataframe(summary_df_result) 
                    
                    st.download_button( 
                        label="📥 下载分析结果 Excel", 
                        data=excel_data, 
                        file_name=f"ROI_Analysis_Result_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx", 
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" 
                    ) 
            except Exception as e: 
                st.error(f"读取文件失败: {e}") 
else: 
    st.info("请上传上述两个文件以开始分析。") 

# 说明文档 
with st.expander("📌 使用说明"): 
    st.markdown(""" 
    ### 文件要求： 
    1. **ROI 源数据 (CSV)**: 
       - 第一列应为日期。 
       - 前 6 列为非收入维度列。 
       - 之后应依次包含广告收入列 and 内购收入列。 
    2. **消耗金额数据 (CSV/Excel)**: 
       - 必须包含日期和消耗金额两列（可在上传后选择对应列名）。 
    
    ### 处理流程： 
    - 自动清洗数据中的逗号和异常字符。 
    - 统一日期格式并按日期合并数据。 
    - 生成包含 5 个 Sheet 的分析报表。 
    - **汇总规则**：均值测算、广告均值、内购分成后均值均采用“非零均值”计算逻辑。 
    """) 
