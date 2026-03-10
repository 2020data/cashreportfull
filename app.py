# -*- coding: utf-8 -*-
"""
Created on Tue Mar 10 23:35:28 2026

@author: e010
"""
import streamlit as st
import pandas as pd
import numpy_financial as npf
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime
import io

# ==========================================
# 1. 定義計算與 Word 產生函數
# ==========================================
def calculate_metrics(cash_flows, discount_rate, net_income, initial_investment):
    """計算所有的財務決策指標"""
    npv = npf.npv(discount_rate, cash_flows)
    irr = npf.irr(cash_flows) * 100
    
    pv_inflows = npf.npv(discount_rate, [0] + cash_flows[1:])
    pi = pv_inflows / abs(cash_flows[0])
    
    cumulative = 0
    payback_period = -1
    for i, cf in enumerate(cash_flows):
        if i == 0:
            cumulative += cf
            continue
        if cumulative < 0 and cumulative + cf >= 0:
            payback_period = (i - 1) + abs(cumulative) / cf
            break
        cumulative += cf
        
    dcf = [cf / ((1 + discount_rate) ** i) for i, cf in enumerate(cash_flows)]
    d_cumulative = 0
    d_payback_period = -1
    for i, cf in enumerate(dcf):
        if i == 0:
            d_cumulative += cf
            continue
        if d_cumulative < 0 and d_cumulative + cf >= 0:
            d_payback_period = (i - 1) + abs(d_cumulative) / cf
            break
        d_cumulative += cf
        
    arr = (net_income / abs(initial_investment)) * 100

    return npv, irr, pi, payback_period, d_payback_period, arr, dcf

def generate_word_report(project_name, evaluator_name, inputs, cf_data, metrics):
    """產生包含封面與所有指標的 Word 報告"""
    doc = Document()
    
    # ==========================
    # --- 製作封面頁 (Cover Page) ---
    # ==========================
    # 加入大標題並置中
    title = doc.add_heading('資本預算綜合評估報告', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # 加入一些空白行讓版面好看
    doc.add_paragraph('\n\n\n')
    
    # 加入專案名稱、評價人員與日期
    p_cover = doc.add_paragraph()
    p_cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cover.add_run(f"專案名稱：{project_name}\n").bold = True
    
    # 如果使用者沒填寫評價人員，就顯示「未提供」
    final_evaluator = evaluator_name.strip() if evaluator_name.strip() else "未提供"
    p_cover.add_run(f"評價人員：{final_evaluator}\n")
    
    # 自動抓取當天日期
    today_str = datetime.now().strftime("%Y 年 %m 月 %d 日")
    p_cover.add_run(f"製作日期：{today_str}\n")
    
    # 加入分頁符號，讓後面的內容跳到第二頁
    doc.add_page_break()
    
    # ==========================
    # --- 報告內文 (Main Content) ---
    # ==========================
    doc.add_heading(f'{project_name}：效益評估明細', level=1)
    
    doc.add_heading('1. 專案基本參數', level=2)
    p1 = doc.add_paragraph()
    p1.add_run(f"新機器成本：{inputs['machine_cost']:,} 萬元\n")
    p1.add_run(f"預計使用年限：{inputs['years']} 年\n")
    p1.add_run(f"資金成本(折現率)：{inputs['discount_rate']*100:.1f} %\n")
    
    doc.add_heading('2. 現金流量彙總表 (單位：萬元)', level=2)
    table = doc.add_table(rows=4, cols=len(cf_data['cash_flows'])+1)
    table.style = 'Table Grid'
    
    headers = ['現金流量項目'] + [f'第{i}年' for i in range(len(cf_data['cash_flows']))]
    for i, header in enumerate(headers):
        table.cell(0, i).text = header
        
    row_titles = ['投資現金流量', '營運現金流量', '撤資現金流量']
    table.cell(1, 0).text = row_titles[0]
    table.cell(1, 1).text = f"{cf_data['invest_cf']:,.0f}"
    
    table.cell(2, 0).text = row_titles[1]
    for i in range(1, len(cf_data['cash_flows'])-1):
        table.cell(2, i+1).text = f"{cf_data['operating_cf']:,.0f}"
        
    table.cell(3, 0).text = row_titles[2]
    table.cell(3, len(cf_data['cash_flows'])).text = f"{cf_data['terminal_cf']:,.0f}"
    
    doc.add_heading('3. 投資決策指標綜合評估', level=2)
    p2 = doc.add_paragraph()
    
    npv, irr, pi, pb, dpb, arr, _ = metrics
    p2.add_run(f"1. 淨現值 (NPV)：{npv:,.2f} 萬元\n").bold = True
    p2.add_run(f"2. 內部報酬率 (IRR)：{irr:.2f} %\n").bold = True
    p2.add_run(f"3. 獲利指數 (PI)：{pi:.2f}\n").bold = True
    
    pb_str = f"{pb:.2f} 年" if pb > 0 else "年限內無法回收"
    p2.add_run(f"4. 回收期間 (Payback)：{pb_str}\n").bold = True
    
    dpb_str = f"{dpb:.2f} 年" if dpb > 0 else "年限內無法回收"
    p2.add_run(f"5. 折現回收期間：{dpb_str}\n").bold = True
    
    p2.add_run(f"6. 會計報酬率 (ARR)：{arr:.2f} %\n").bold = True

    doc.add_heading('4. 總結建議', level=2)
    if npv > 0 and irr > inputs['discount_rate']*100:
        doc.add_paragraph('👉 結論：NPV 大於 0 且 IRR 高於資金成本，此投資方案具備財務可行性，建議接受。')
    else:
        doc.add_paragraph('👉 結論：財務指標未達標，此投資方案將減損公司價值或不具效益，建議拒絕或重新評估。')

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# 2. Streamlit 網頁介面設計
# ==========================================
st.set_page_config(page_title="全方位資本預算系統", layout="wide")
st.title("💼 全方位資本預算分析系統")
st.markdown("透過側邊欄設定參數，右側分頁將自動計算並視覺化 **6 大投資決策指標**。")

# --- 側邊欄：輸入參數 ---
with st.sidebar:
    st.header("📝 專案與人員資訊")
    # 專案名稱
    raw_project_name = st.text_input("專案名稱 (可留空)", placeholder="例如：A廠房擴建計畫")
    final_project_name = raw_project_name.strip() if raw_project_name.strip() else "預設投資專案"
    
    # 新增：評價人員姓名
    evaluator_name = st.text_input("評價人員姓名 (可留空)", placeholder="例如：財務部 王小明")
    
    st.divider()
    
    st.header("⚙️ 參數設定區")
    st.subheader("1. 投資與稅務")
    machine_cost = st.number_input("新機器成本 (萬元)", value=5000)
    old_salvage = st.number_input("舊機器處分所得 (萬元)", value=60)
    tax_credit_rate = st.number_input("投資抵減稅率 (%)", value=13.0) / 100
    wc_increase = st.number_input("營運資金增加額 (萬元)", value=100)
    tax_rate = st.number_input("公司所得稅率 (%)", value=25.0) / 100
    
    st.subheader("2. 營運預測")
    years = st.number_input("使用年限 (年)", value=5, min_value=1)
    sales_qty = st.number_input("每年產銷量 (萬件)", value=100)
    unit_price = st.number_input("每件售價 (元)", value=50)
    var_cost_rate = st.number_input("變動成本比例 (%)", value=50.0) / 100
    fixed_cost = st.number_input("固定成本 (萬元)", value=800)
    new_salvage = st.number_input("期末預計殘值 (萬元)", value=100)
    
    st.subheader("3. 財務基準")
    discount_rate = st.number_input("資金成本/折現率 (%)", value=10.0) / 100

# --- 背景計算 ---
tax_benefit_new = machine_cost * tax_credit_rate
tax_expense_old = old_salvage * tax_rate
invest_cf = -machine_cost + old_salvage + tax_benefit_new - tax_expense_old - wc_increase

revenue = sales_qty * unit_price
var_cost = revenue * var_cost_rate
depreciation = machine_cost / years
pre_tax_profit = revenue - var_cost - fixed_cost - depreciation
operating_tax = pre_tax_profit * tax_rate
net_income = pre_tax_profit - operating_tax
operating_cf = net_income + depreciation

tax_expense_salvage = new_salvage * tax_rate
terminal_cf = new_salvage - tax_expense_salvage + wc_increase

cash_flows = [invest_cf] + [operating_cf] * (years - 1) + [operating_cf + terminal_cf]

metrics = calculate_metrics(cash_flows, discount_rate, net_income, invest_cf)
npv, irr, pi, pb, dpb, arr, dcf = metrics

inputs_dict = {'machine_cost': machine_cost, 'years': years, 'discount_rate': discount_rate}
cf_dict = {'invest_cf': invest_cf, 'operating_cf': operating_cf, 'terminal_cf': terminal_cf, 'cash_flows': cash_flows}

# ==========================================
# 3. 主畫面分頁 (Tabs)
# ==========================================
# 顯示當前專案名稱與評價人員
col_title1, col_title2 = st.columns([3, 1])
with col_title1:
    st.markdown(f"### 📋 目前評估專案：**{final_project_name}**")
with col_title2:
    st.markdown(f"**評價人員：** {evaluator_name if evaluator_name else '未填寫'}")

tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8 = st.tabs([
    "📊 現金流量表", "1️⃣ NPV", "2️⃣ IRR", 
    "3️⃣ PI", "4️⃣ 回收期", "5️⃣ 折現回收期", "6️⃣ ARR", "📥 產出報告"
])

with tab1:
    st.subheader("專案各期現金流量彙總")
    df_cf = pd.DataFrame({
        "年份": [f"第 {i} 年" for i in range(years + 1)],
        "原始現金流量 (萬元)": cash_flows,
        "折現後現金流量 (萬元)": dcf
    })
    st.dataframe(df_cf.style.format({"原始現金流量 (萬元)": "{:,.2f}", "折現後現金流量 (萬元)": "{:,.2f}"}), use_container_width=True)
    st.bar_chart(df_cf.set_index("年份")["原始現金流量 (萬元)"])

with tab2:
    st.metric("專案淨現值 (NPV)", f"{npv:,.2f} 萬元", delta="建議投資" if npv > 0 else "拒絕投資", delta_color="normal" if npv>0 else "inverse")
with tab3:
    st.metric("內部報酬率 (IRR)", f"{irr:.2f} %", delta=f"大於資金成本" if irr > discount_rate*100 else "小於資金成本", delta_color="normal" if irr > discount_rate*100 else "inverse")
with tab4:
    st.metric("獲利指數 (PI)", f"{pi:.2f}", delta="大於 1" if pi > 1 else "小於 1", delta_color="normal" if pi>1 else "inverse")
with tab5:
    if pb > 0: st.metric("回收期間", f"{pb:.2f} 年")
    else: st.error("在預計使用年限內，無法回收期初投資成本！")
with tab6:
    if dpb > 0: st.metric("折現回收期間", f"{dpb:.2f} 年")
    else: st.error("於年限內無法回收投資本金！")
with tab7:
    st.metric("會計報酬率 (ARR)", f"{arr:.2f} %")

# --- Tab 8: 下載報告 ---
with tab8:
    st.subheader("📑 產出正式評估報告")
    st.write(f"系統已為您彙整 **{final_project_name}** 的 6 大決策指標與現金流量表，點擊下方按鈕即可下載含有專屬封面頁的 Word 檔案。")
    
    # 傳入專案名稱與評價人員姓名
    doc_buffer = generate_word_report(final_project_name, evaluator_name, inputs_dict, cf_dict, metrics)
    
    st.download_button(
        label=f"📥 下載 {final_project_name} 評估報告 (Word)",
        data=doc_buffer,
        file_name=f"{final_project_name}_評估報告.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary"
    )