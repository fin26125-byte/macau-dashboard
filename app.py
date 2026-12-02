import os
import pandas as pd
import streamlit as st

# 1. 页面基本配置
st.set_page_config(
    page_title="嘉实投研 | 澳门博彩业多维数据看板",
    page_icon="📊",
    layout="wide",
)

# 2. 注入“嘉实红白 (Harvest Red & White)”专属机构定制 CSS
st.markdown(
    """
    <style>
    .stApp {
        background-color: #FFFFFF;
        color: #1F2937;
    }
    .harvest-header {
        background-color: #FFFFFF;
        padding: 20px 25px;
        border-left: 6px solid #C8102E;
        border-bottom: 1px solid #E5E7EB;
        margin-bottom: 24px;
        box-shadow: 0 2px 6px rgba(0, 0, 0, 0.04);
    }
    .harvest-title {
        color: #C8102E;
        font-size: 28px;
        font-weight: 700;
        margin: 0;
        letter-spacing: 0.5px;
    }
    .harvest-subtitle {
        color: #6B7280;
        font-size: 14px;
        margin-top: 6px;
        margin-bottom: 0;
    }
    [data-testid="stSidebar"] {
        background-color: #F9FAFB;
        border-right: 1px solid #E5E7EB;
    }
    .section-header {
        color: #111827;
        font-size: 20px;
        font-weight: 600;
        border-bottom: 2px solid #C8102E;
        padding-bottom: 6px;
        margin-top: 20px;
        margin-bottom: 16px;
        display: inline-block;
    }
    </style>
""",
    unsafe_allow_html=True,
)

# 渲染专属品牌页眉
st.markdown(
    """
    <div class="harvest-header">
        <p class="harvest-title">澳门博彩与旅游行业数据监控看板</p>
        <p class="harvest-subtitle">Fixed Income & Macro Research | 数据源：Gaming.xlsx 动态同步</p>
    </div>
""",
    unsafe_allow_html=True,
)


# 3. 读取 Excel 中的所有 Sheet
@st.cache_data
def load_all_sheets():
  file_path = "Gaming.xlsx"
  if os.path.exists(file_path):
    try:
      sheets_dict = pd.read_excel(file_path, sheet_name=None)
      return sheets_dict
    except Exception as e:
      st.error(f"读取 Excel 文件出错: {e}")
      return {}
  else:
    return {}


sheets_dict = load_all_sheets()

if sheets_dict:
  valid_sheets = {
      name: df for name, df in sheets_dict.items() if not df.empty
  }

  if not valid_sheets:
    st.warning("Excel 中没有发现有效的数据表。")
  else:
    # 侧边栏导航
    st.sidebar.markdown("### 📑 投研数据目录")
    st.sidebar.caption("按 Gaming.xlsx 子表单顺序排列")
    sheet_list = list(valid_sheets.keys())

    view_mode = st.sidebar.radio(
        "页面展示模式：", ["逐个表单详细查看", "全部表单顺序总览"]
    )

    if view_mode == "逐个表单详细查看":
      selected_sheet = st.sidebar.selectbox("选择要查看的表单：", sheet_list)
      sheets_to_show = {selected_sheet: valid_sheets[selected_sheet]}
    else:
      sheets_to_show = valid_sheets

    # 4. 逐个渲染每个子表单
    for sheet_name, df in sheets_to_show.items():
      st.markdown(
          f'<div class="section-header">{sheet_name}</div>',
          unsafe_allow_html=True,
      )

      # 清理全空行/列
      df_clean = df.dropna(how="all").dropna(axis=1, how="all")

      # 展示清晰的数据表格
      st.dataframe(df_clean, use_container_width=True)

      # 智能可视化：根据不同的表单类型匹配最佳图表
      numeric_df = df_clean.select_dtypes(include=["number"])

      if not numeric_df.empty:
        harvest_colors = [
            "#C8102E",
            "#4B5563",
            "#E05263",
            "#9CA3AF",
            "#7F1D1D",
            "#D1D5DB",
        ]
        cols_count = len(numeric_df.columns)
        active_colors = (harvest_colors * (cols_count // 6 + 1))[:cols_count]

        if "market share" in sheet_name.lower():
          st.caption("📈 图表分析：各大运营商市场份额与营收对比")
          st.bar_chart(numeric_df, color=active_colors)
        else:
          st.caption("📈 图表分析：宏观指标多年度趋势及变动")
          st.line_chart(numeric_df, color=active_colors)

      st.markdown("<br>", unsafe_allow_html=True)

else:
  st.warning("未找到 Gaming.xlsx 文件，请确保它与 app.py 在同一目录下。")

st.sidebar.divider()
st.sidebar.markdown("**Harvest Global Investments**")
st.sidebar.caption("内部投研自动化数据平台")
