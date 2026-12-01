import io
import calendar
from datetime import date
import requests
import streamlit as st
import pandas as pd
import plotly.express as px

st.set_page_config(page_title="儲蓄與漏財診斷", page_icon="💰", layout="centered")

# --- 預設設定 ---
DEFAULT_INCOME = 33500.0
DEFAULT_TARGET_SAVINGS = 4500.0
FIXED_BILLS_TOTAL = 20819.33

HIGH_RISK_CATS = ["假日飲食", "同事晚飯", "啤酒小食"]

FIXED_BILLS = [
    ("家用", 20000.0, "銀行轉帳", "每月家用"),
    ("電話費", 293.0, "信用卡", "電話月費"),
    ("上網費", 176.0, "信用卡", "寬頻月費"),
    ("AIA 保險", 330.33, "信用卡", "每月保費"),
    ("HKT 附加費", 20.0, "信用卡", "HKT 自動轉賬"),
]

BUS_PRESETS = [
    ("505+78A 來回", 50.2, "固定車費"),
    ("89X", 8.6, "其它車費"),
    ("1A", 8.2, "其它車費"),
    ("78C", 19.6, "其它車費"),
    ("13M", 5.1, "其它車費"),
]

FLOAT_CATS = [
    "假日飲食", "同事晚飯", "啤酒小食", "的士",
    "家庭用品", "倉鼠用品", "頭髮", "其它車費", "其他"
]

PAYMENT_METHODS = ["八達通", "信用卡", "AlipayHK", "PayMe/FPS", "現金", "銀行轉帳"]


# --- Apps Script API 連線（含 API_TOKEN 驗證） ---
def get_gas_url():
    return st.secrets["GAS_URL"].strip()


def get_api_token():
    return st.secrets["API_TOKEN"].strip()


@st.cache_data(ttl=60)
def load_data():
    resp = requests.get(
        get_gas_url(),
        params={"token": get_api_token()},
        timeout=20
    )
    if resp.status_code != 200:
        raise RuntimeError(f"HTTP 狀態碼錯誤：{resp.status_code}")
    try:
        data = resp.json()
    except Exception:
        raise RuntimeError("回傳內容不是 JSON，請確認 Apps Script 部署時『誰可以存取』已設為『所有人』，且網址以 /exec 結尾。")
    if data.get("status") != "ok":
        raise RuntimeError(data.get("message", "Apps Script 回傳錯誤"))

    df_tx = pd.DataFrame(data.get("transactions", []))
    df_budget = pd.DataFrame(data.get("budget", []))
    return df_tx, df_budget


def append_rows(rows):
    resp = requests.post(
        get_gas_url(),
        params={"token": get_api_token()},
        json={"action": "append", "token": get_api_token(), "rows": rows},
        timeout=20
    )
    resp.raise_for_status()
    st.cache_data.clear()


def delete_row(row_index):
    resp = requests.post(
        get_gas_url(),
        params={"token": get_api_token()},
        json={"action": "delete", "token": get_api_token(), "row_index": int(row_index)},
        timeout=20
    )
    resp.raise_for_status()
    st.cache_data.clear()


# --- 報表生成工具 ---
def build_budget_comparison(mdf, df_budget):
    cat_sum = mdf.groupby("Category").agg(
        次數=("Amount", "count"),
        已花=("Amount", "sum")
    ).reset_index()

    if df_budget.empty:
        cat_sum["預算"] = 0.0
        cat_sum["剩餘"] = -cat_sum["已花"]
        cat_sum["使用率(%)"] = 0.0
        cat_sum["狀態"] = "未設預算"
        return cat_sum.rename(columns={"Category": "分類"})

    merged = pd.merge(df_budget[["Category", "Monthly_Limit"]], cat_sum, on="Category", how="left").fillna(0)
    merged["Monthly_Limit"] = pd.to_numeric(merged["Monthly_Limit"], errors="coerce").fillna(0.0)
    merged["次數"] = merged["次數"].astype(int)
    merged["剩餘"] = merged["Monthly_Limit"] - merged["已花"]
    merged["使用率(%)"] = (merged["已花"] / merged["Monthly_Limit"].replace(0, 1) * 100).round(1)
    merged["狀態"] = merged["使用率(%)"].apply(
        lambda x: "🔴 超支" if x >= 100 else ("🟡 注意" if x >= 80 else "🟢 安全")
    )
    return merged.rename(columns={"Category": "分類", "Monthly_Limit": "預算"})[
        ["分類", "次數", "已花", "預算", "剩餘", "使用率(%)", "狀態"]
    ]


def generate_excel_report(selected_month, monthly_income, target_savings, total_spent, comp_df, mdf):
    output = io.BytesIO()
    projected_savings = monthly_income - total_spent
    savings_rate = (projected_savings / monthly_income * 100) if monthly_income > 0 else 0

    summary_df = pd.DataFrame([
        {"項目": "報告月份", "數值": selected_month},
        {"項目": "設定月入 (HK$)", "數值": monthly_income},
        {"項目": "目標儲蓄 (HK$)", "數值": target_savings},
        {"項目": "本月總支出 (HK$)", "數值": round(total_spent, 2)},
        {"項目": "本月預計結餘 (HK$)", "數值": round(projected_savings, 2)},
        {"項目": "實際儲蓄率 (%)", "數值": round(savings_rate, 1)},
    ])

    hr_df = mdf[mdf["Category"].isin(HIGH_RISK_CATS)][
        ["Date", "Category", "Amount", "Payment", "Note"]
    ].sort_values(by="Date", ascending=False)

    detail_df = mdf[["Date", "Category", "Tag", "Payment", "Amount", "Note"]].sort_values(
        by="Date", ascending=False
    )

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="月度總結", index=False)
        comp_df.to_excel(writer, sheet_name="預算對比", index=False)
        hr_df.to_excel(writer, sheet_name="高危漏財明細", index=False)
        detail_df.to_excel(writer, sheet_name="全月支出明細", index=False)

    return output.getvalue()


def generate_html_report(selected_month, monthly_income, target_savings, total_spent, comp_df, mdf):
    projected_savings = monthly_income - total_spent
    savings_rate = (projected_savings / monthly_income * 100) if monthly_income > 0 else 0
    hr_spent = mdf[mdf["Category"].isin(HIGH_RISK_CATS)]["Amount"].sum()

    budget_rows = ""
    for _, r in comp_df.iterrows():
        row_bg = "#fff5f5" if "超支" in str(r["狀態"]) else ("#fffdf0" if "注意" in str(r["狀態"]) else "#ffffff")
        budget_rows += f"""
        <tr style="background:{row_bg};">
            <td>{r['分類']}</td>
            <td style="text-align:center;">{int(r['次數'])}</td>
            <td style="text-align:right;">${r['已花']:,.2f}</td>
            <td style="text-align:right;">${r['預算']:,.2f}</td>
            <td style="text-align:right;">${r['剩餘']:,.2f}</td>
            <td style="text-align:center;">{r['使用率(%)']}%</td>
            <td style="text-align:center;">{r['狀態']}</td>
        </tr>"""

    tx_rows = ""
    for _, r in mdf.sort_values(by="Date", ascending=False).iterrows():
        tx_rows += f"""
        <tr>
            <td>{r['Date']}</td>
            <td>{r['Category']}</td>
            <td>{r['Payment']}</td>
            <td style="text-align:right;">${r['Amount']:,.2f}</td>
            <td>{r['Note']}</td>
        </tr>"""

    html = f"""<!DOCTYPE html>
<html lang="zh-HK">
<head>
<meta charset="UTF-8">
<title>{selected_month} 個人收支與漏財診斷報告</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Noto Sans TC", "Microsoft JhengHei", sans-serif; color: #222; max-width: 820px; margin: 24px auto; padding: 0 16px; }}
  h1 {{ border-bottom: 2px solid #1a73e8; padding-bottom: 8px; font-size: 22px; }}
  h2 {{ margin-top: 28px; font-size: 16px; color: #1a73e8; }}
  .kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 16px 0; }}
  .kpi {{ background: #f8f9fa; border: 1px solid #e0e0e0; border-radius: 8px; padding: 12px; }}
  .kpi-label {{ font-size: 12px; color: #666; }}
  .kpi-val {{ font-size: 20px; font-weight: bold; margin-top: 4px; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 13px; }}
  th, td {{ border: 1px solid #ddd; padding: 7px 8px; }}
  th {{ background: #1e3a5f; color: #fff; text-align: left; }}
  .note {{ font-size: 12px; color: #666; margin-top: 24px; }}
  @media print {{ body {{ margin: 0; }} }}
</style>
</head>
<body>
  <h1>💰 {selected_month} 個人收支與漏財診斷報告</h1>
  <div class="kpi-grid">
    <div class="kpi"><div class="kpi-label">本月總支出</div><div class="kpi-val">${total_spent:,.0f}</div></div>
    <div class="kpi"><div class="kpi-label">預計本月結餘</div><div class="kpi-val">${projected_savings:,.0f}</div></div>
    <div class="kpi"><div class="kpi-label">實際儲蓄率</div><div class="kpi-val">{savings_rate:.1f}%</div></div>
    <div class="kpi"><div class="kpi-label">三大高危項目合計</div><div class="kpi-val">${hr_spent:,.0f}</div></div>
  </div>

  <h2>一、開支預算對比</h2>
  <table>
    <thead>
      <tr><th>分類</th><th style="text-align:center;">次數</th><th style="text-align:right;">已花</th><th style="text-align:right;">預算</th><th style="text-align:right;">剩餘</th><th style="text-align:center;">使用率</th><th style="text-align:center;">狀態</th></tr>
    </thead>
    <tbody>{budget_rows}</tbody>
  </table>

  <h2>二、全月支出明細（共 {len(mdf)} 筆）</h2>
  <table>
    <thead>
      <tr><th>日期</th><th>分類</th><th>付款方式</th><th style="text-align:right;">金額</th><th>備註</th></tr>
    </thead>
    <tbody>{tx_rows}</tbody>
  </table>
  <p class="note">報告生成日期：{date.today()}｜設定月入：HK${monthly_income:,.0f}｜目標儲蓄：HK${target_savings:,.0f}</p>
</body>
</html>"""
    return html.encode("utf-8")


# --- 側邊欄：財務目標設定 ---
with st.sidebar:
    st.header("⚙️ 財務目標設定")
    monthly_income = st.number_input("每月實收月入 (HK$)", value=DEFAULT_INCOME, step=500.0)
    target_savings = st.number_input("每月目標儲蓄 (HK$)", value=DEFAULT_TARGET_SAVINGS, step=500.0)
    max_spend_allowed = monthly_income - target_savings
    st.metric("本月總消費紅線", f"HK${max_spend_allowed:,.0f}")
    if st.button("🔄 重新整理 Google Sheet 資料", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

st.title("💰 個人儲蓄與漏財診斷")

try:
    df_tx, df_budget = load_data()
except Exception as e:
    st.error(f"無法連接 Apps Script：{e}")
    st.stop()

current_ym = date.today().strftime("%Y-%m")

if not df_tx.empty:
    df_tx["Date_dt"] = pd.to_datetime(df_tx["Date"], errors="coerce")
    df_tx["Amount"] = pd.to_numeric(df_tx["Amount"], errors="coerce").fillna(0.0)
    df_tx["YearMonth"] = df_tx["Date_dt"].dt.strftime("%Y-%m")

tab1, tab2, tab3, tab4 = st.tabs(["⚡ 極速記帳", "🚨 漏財診斷", "📄 匯出 Report", "📋 明細管理"])

# ==================== TAB 1: 極速記帳 ====================
with tab1:
    st.subheader(f"1️⃣ 每月固定帳單 (${FIXED_BILLS_TOTAL:,.2f})")
    already_imported = False
    if not df_tx.empty:
        already_imported = ((df_tx["YearMonth"] == current_ym) & (df_tx["Category"] == "家用")).any()

    if already_imported:
        st.success(f"✅ {current_ym} 固定帳單（家用、電話、上網、AIA、HKT）已匯入。")
    else:
        if st.button(f"📅 一鍵匯入本月 5 項固定帳單 (${FIXED_BILLS_TOTAL:,.2f})", type="primary", use_container_width=True):
            today_str = str(date.today())
            rows_to_add = [
                [today_str, "支出", cat, "固定開支", pay, amt, note]
                for cat, amt, pay, note in FIXED_BILLS
            ]
            append_rows(rows_to_add)
            st.toast("已匯入 5 筆本月固定帳單！", icon="✅")
            st.rerun()

    st.divider()

    st.subheader("2️⃣ 常用車費一鍵記帳")
    cols = st.columns(3)
    for idx, (route, fare, cat) in enumerate(BUS_PRESETS):
        if cols[idx % 3].button(f"🚌 {route}\n${fare}", use_container_width=True):
            append_rows([[str(date.today()), "支出", cat, "必要", "八達通", fare, route]])
            st.toast(f"已記錄：{route} (${fare})", icon="🚌")
            st.rerun()

    st.divider()

    st.subheader("3️⃣ 浮動與飲食消費記帳")
    with st.form("float_entry", clear_on_submit=True):
        c1, c2 = st.columns(2)
        with c1:
            tx_date = st.date_input("日期", value=date.today())
            category = st.selectbox("分類", FLOAT_CATS)
        with c2:
            amount = st.number_input("金額 (HK$)", min_value=0.0, step=10.0, format="%.2f")
            payment = st.selectbox("付款方式", PAYMENT_METHODS)

        note = st.text_input("備註（例：譚仔、7-11買啤酒、收工搭的士）")
        submitted = st.form_submit_button("💾 儲存記錄", use_container_width=True)

        if submitted:
            if amount <= 0:
                st.warning("請輸入大於 0 的金額。")
            else:
                tag = "重點監控" if category in HIGH_RISK_CATS else ("彈性" if category == "的士" else "必要")
                append_rows([[str(tx_date), "支出", category, tag, payment, float(amount), note]])
                st.success(f"已記錄：{category} HK${amount:,.2f}（{tag}）")
                st.rerun()

# ==================== TAB 2: 漏財診斷 ====================
with tab2:
    if df_tx.empty or df_tx["YearMonth"].dropna().empty:
        st.info("目前未有記帳記錄，請先到「⚡ 極速記帳」匯入本月固定帳單或新增一筆消費。")
    else:
        months = sorted(df_tx["YearMonth"].dropna().unique(), reverse=True)
        selected_month = st.selectbox("選擇分析月份", months, key="diag_month")
        mdf = df_tx[(df_tx["YearMonth"] == selected_month) & (df_tx["Type"] == "支出")]

        total_spent = mdf["Amount"].sum()
        projected_savings = monthly_income - total_spent
        savings_gap = projected_savings - target_savings

        today = date.today()
        y, m = map(int, selected_month.split("-"))
        days_in_month = calendar.monthrange(y, m)[1]
        days_left = max(1, days_in_month - today.day + 1) if (y == today.year and m == today.month) else 1

        fixed_cats = [x[0] for x in FIXED_BILLS]
        fixed_spent = mdf[mdf["Category"].isin(fixed_cats)]["Amount"].sum()
        effective_total_spent = total_spent + max(0.0, FIXED_BILLS_TOTAL - fixed_spent)
        remaining_allowable = max(0.0, max_spend_allowed - effective_total_spent)
        safe_daily = remaining_allowable / days_left

        m1, m2, m3 = st.columns(3)
        m1.metric("本月已花", f"${total_spent:,.0f}")
        m2.metric(
            "預計本月結餘",
            f"${projected_savings:,.0f}",
            delta=f"{'達標' if savings_gap >= 0 else '差'} ${abs(savings_gap):,.0f}",
            delta_color="normal" if savings_gap >= 0 else "inverse"
        )
        m3.metric(f"今日安全可用 (餘{days_left}日)", f"${safe_daily:,.0f}")

        st.divider()

        st.subheader("🚨 三大高危漏財監控")
        budget_map = {}
        if not df_budget.empty:
            budget_map = dict(zip(
                df_budget["Category"],
                pd.to_numeric(df_budget["Monthly_Limit"], errors="coerce").fillna(0)
            ))

        hr_total_spent, hr_total_limit = 0.0, 0.0
        for cat in HIGH_RISK_CATS:
            cat_df = mdf[mdf["Category"] == cat]
            spent = cat_df["Amount"].sum()
            count = len(cat_df)
            limit = budget_map.get(cat, 1000.0)
            hr_total_spent += spent
            hr_total_limit += limit

            pct = (spent / limit) if limit > 0 else 0
            status = "🔴 超支！" if pct >= 1.0 else ("🟡 警戒（過 75%）" if pct >= 0.75 else "🟢 安全")
            remain = limit - spent

            col_a, col_b = st.columns([3, 1])
            col_a.markdown(f"**{cat}**（本月 {count} 次）— 已花 **${spent:,.0f}** / ${limit:,.0f}　{status}")
            col_b.markdown(f"餘額：**${remain:,.0f}**")
            st.progress(min(pct, 1.0))

        hr_pct = (hr_total_spent / hr_total_limit * 100) if hr_total_limit > 0 else 0
        if hr_total_spent > hr_total_limit:
            st.error(f"⚠️ 三大高危項目合計已花 ${hr_total_spent:,.0f}，超出總預算 ${hr_total_limit:,.0f}（{hr_pct:.1f}%）！")
        else:
            st.info(f"三大高危項目合計：已花 ${hr_total_spent:,.0f} / 上限 ${hr_total_limit:,.0f}（{hr_pct:.1f}%），尚餘 ${hr_total_limit - hr_total_spent:,.0f}。")

        st.divider()

        st.subheader("📊 開支預算狀態")
        comp_df = build_budget_comparison(mdf, df_budget)
        st.dataframe(comp_df, hide_index=True, use_container_width=True)

        float_mdf = mdf[~mdf["Category"].isin(fixed_cats)]
        if not float_mdf.empty:
            c_left, c_right = st.columns(2)
            with c_left:
                st.subheader("非固定開支佔比")
                fig1 = px.pie(float_mdf, values="Amount", names="Category", hole=0.4)
                fig1.update_layout(margin=dict(t=10, b=10, l=10, r=10), height=280)
                st.plotly_chart(fig1, use_container_width=True)
            with c_right:
                st.subheader("付款方式分佈")
                pay_df = float_mdf.groupby("Payment")["Amount"].sum().reset_index().sort_values("Amount", ascending=False)
                fig2 = px.bar(pay_df, x="Payment", y="Amount", text_auto=".0f")
                fig2.update_layout(margin=dict(t=10, b=10, l=10, r=10), height=280, xaxis_title="", yaxis_title="HK$")
                st.plotly_chart(fig2, use_container_width=True)

# ==================== TAB 3: 匯出月結 Report ====================
with tab3:
    st.subheader("📄 生成及下載月結報告")
    if df_tx.empty or df_tx["YearMonth"].dropna().empty:
        st.info("目前未有資料可生成報告，請先新增記帳記錄。")
    else:
        months = sorted(df_tx["YearMonth"].dropna().unique(), reverse=True)
        rep_month = st.selectbox("選擇報表月份", months, key="rep_month")
        rep_mdf = df_tx[(df_tx["YearMonth"] == rep_month) & (df_tx["Type"] == "支出")]

        rep_total = rep_mdf["Amount"].sum()
        rep_comp = build_budget_comparison(rep_mdf, df_budget)
        rep_savings = monthly_income - rep_total
        rep_rate = (rep_savings / monthly_income * 100) if monthly_income > 0 else 0

        col_dl1, col_dl2 = st.columns(2)
        with col_dl1:
            excel_bytes = generate_excel_report(
                rep_month, monthly_income, target_savings, rep_total, rep_comp, rep_mdf
            )
            st.download_button(
                label="📊 下載 Excel 月結報表 (.xlsx)",
                data=excel_bytes,
                file_name=f"Finance_Report_{rep_month}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary"
            )
        with col_dl2:
            html_bytes = generate_html_report(
                rep_month, monthly_income, target_savings, rep_total, rep_comp, rep_mdf
            )
            st.download_button(
                label="🖨️ 下載可列印/存PDF報告 (.html)",
                data=html_bytes,
                file_name=f"Finance_Report_{rep_month}.html",
                mime="text/html",
                use_container_width=True
            )

        st.caption("提示：下載 `.html` 報告後用手機或電腦瀏覽器開啟，按「列印 → 另存 PDF」即可獲得完整繁體中文排版 PDF。")

        st.divider()
        st.subheader("📝 文字版月結摘要（可一鍵複製）")
        over_cats = rep_comp[rep_comp["狀態"].str.contains("超支")]["分類"].tolist()
        hr_sum = rep_mdf[rep_mdf["Category"].isin(HIGH_RISK_CATS)]["Amount"].sum()

        summary_text = f"""【{rep_month} 個人收支月結報告】
• 設定月入：HK${monthly_income:,.0f}
• 本月支出：HK${rep_total:,.2f}（共 {len(rep_mdf)} 筆）
• 預計結餘：HK${rep_savings:,.2f}（儲蓄率 {rep_rate:.1f}%）
• 儲蓄目標：HK${target_savings:,.0f}（{'✅ 達標' if rep_savings >= target_savings else '⚠️ 未達標'}）
• 三大高危項目合計（假日飲食/同事晚飯/啤酒小食）：HK${hr_sum:,.2f}
• 本月超支分類：{', '.join(over_cats) if over_cats else '無（全部在預算內）'}"""

        st.code(summary_text, language=None)

# ==================== TAB 4: 明細管理 ====================
with tab4:
    if df_tx.empty:
        st.info("暫無資料。")
    else:
        st.subheader("📋 最近消費明細")
        display_df = df_tx.sort_values(by="SheetRow", ascending=False)[
            ["SheetRow", "Date", "Category", "Amount", "Payment", "Tag", "Note"]
        ]
        st.dataframe(display_df, hide_index=True, use_container_width=True)

        st.divider()
        st.subheader("🗑️ 刪除記錯的帳目")
        row_options = {
            f"第 {r['SheetRow']} 列 | {r['Date']} | {r['Category']} | ${r['Amount']} ({r['Note']})": r["SheetRow"]
            for _, r in display_df.head(30).iterrows()
        }
        selected_label = st.selectbox("選擇要刪除的記錄（顯示最近 30 筆）", list(row_options.keys()))
        if st.button("確認刪除此筆記錄", type="secondary"):
            delete_row(row_options[selected_label])
            st.toast("已從 Google Sheet 刪除該筆記錄！", icon="🗑️")
            st.rerun()
