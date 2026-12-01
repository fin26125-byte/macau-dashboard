import os
import pandas as pd

# 1. 自动生成底层数据 Excel 文件
data = {
    "月份": ["2026-07", "2026-08", "2026-09", "2026-10"],
    "入境旅客总人次": [3100000, 3400000, 2900000, 3216535],
    "博彩毛收入(百万澳门元)": [18600, 19200, 17500, 19500],
}
df = pd.DataFrame(data)
df.to_excel("macau_monthly_stats.xlsx", sheet_name="Summary", index=False)
print("已成功创建：macau_monthly_stats.xlsx")

# 2. 自动生成网页看板代码 app.py 文件
app_code = '''import streamlit as st
import pandas as pd
import os

st.set_page_config(page_title="澳门旅游与博彩业看板", page_icon="🇲🇴", layout="wide")

st.title("🇲🇴 澳门旅游与博彩业数据监控看板")
st.markdown("通过 Python 自动化与 Streamlit 构建的个人专属数据中心。")

@st.cache_data
def load_data():
    file_path = "macau_monthly_stats.xlsx"
    if os.path.exists(file_path):
        return pd.read_excel(file_path)
    else:
        default_data = {
            "月份": ["2026-07", "2026-08", "2026-09", "2026-10"],
            "入境旅客总人次": [3100000, 3400000, 2900000, 3216535],
            "博彩毛收入(百万澳门元)": [18600, 19200, 17500, 19500]
        }
        return pd.DataFrame(default_data)

df = load_data()

if not df.empty:
    latest_data = df.iloc[-1]
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric(label="📅 最新统计月份", value=str(latest_data["月份"]))
    with col2:
        st.metric(label="👥 入境旅客总人次", value=f"{int(latest_data['入境旅客总人次']):,}")
    with col3:
        st.metric(label="🎰 博彩毛收入", value=f"{latest_data['博彩毛收入(百万澳门元)']:,.0f} 百万澳门元")

st.divider()

col_left, col_right = st.columns(2)
with col_left:
    st.subheader("📈 入境旅客人数趋势")
    st.line_chart(df.set_index("月份")["入境旅客总人次"], color="#1f77b4")

with col_right:
    st.subheader("📊 博彩毛收入趋势 (百万MOP)")
    st.bar_chart(df.set_index("月份")["博彩毛收入(百万澳门元)"], color="#ff7f0e")

st.subheader("📋 历史详细数据明细")
st.dataframe(df, use_container_width=True)

st.sidebar.header("⚙️ 数据控制台")
st.sidebar.info("提示：看板已成功连接到本地的 Excel 数据仓库。")
'''

with open("app.py", "w", encoding="utf-8") as f:
  f.write(app_code)
print("已成功创建：app.py")