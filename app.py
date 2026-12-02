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
        font-size: 22px;
        font-weight: 600;
        border-bottom: 2px solid #C8102E;
        padding-bottom: 6px;
        margin-top: 25px;
        margin-bottom: 16px;
    }
    .subsection-title {
        color: #374151;
        font-size: 16px;
        font-weight: 600;
        margin-top: 15px;
        margin-bottom: 8px;
        border-left: 4px solid #4B5563;
        padding-left: 8px;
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
        <p class="harvest-subtitle">Fixed Income & Macro Research | 数据源：Gaming.xlsx 智能清洗同步</p>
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

    # 4. 逐个渲染每个子表单并进行智能切割
    for sheet_name, df in sheets_to_show.items():
      st.markdown(
          f'<div class="section-header">📊 {sheet_name}</div>',
          unsafe_allow_html=True,
      )

      # 针对 Monthly GGR 和 Daily GGR 进行“左右双表智能切割”
      if "monthly ggr" in sheet_name.lower() or "daily ggr" in sheet_name.lower():
        # 清理空行
        df_clean = df.dropna(how="all").dropna(axis=1, how="all")

        # 左侧绝对值数据（通常在前 7 列：Month + 2021~2026）
        left_df = df_clean.iloc[:, :7].copy()
        # 将第一行设为列名
        left_df.columns = left_df.iloc[0]
        left_df = left_df.drop(0).reset_index(drop=True)

        # 右侧增长率数据（从第 9 列开始：YoY% 及各年增速）
        right_df = df_clean.iloc[:, 8:].copy()
        if not right_df.empty:
          right_df.columns = right_df.iloc[0]
          right_df = right_df.drop(0).reset_index(drop=True)

        # 左右分栏展示
        col1, col2 = st.columns(2)

        with col1:
          st.markdown(
              '<div class="subsection-title">💰 绝对规模明细 (Absolute Value)'
              "</div>",
              unsafe_allow_html=True,
          )
          st.dataframe(left_df, use_container_width=True)

          # 绘制左侧绝对值趋势图
          try:
            num_l = left_df.set_index(left_df.columns[0]).select_dtypes(
                include=["number"]
            )
            st.caption("趋势分析：多年度绝对规模走势")
            st.line_chart(num_l, color=["#C8102E", "#4B5563", "#E05263"])
          except Exception:
            pass

        with col2:
          if not right_df.empty:
            st.markdown(
                '<div class="subsection-title">📈 同比增速明细 (YoY Growth)'
                "</div>",
                unsafe_allow_html=True,
            )
            st.dataframe(right_df, use_container_width=True)

            # 绘制右侧增速柱状图
            try:
              num_r = right_df.set_index(right_df.columns[0]).select_dtypes(
                  include=["number"]
              )
              st.caption("弹性分析：多年度 YoY 增速对比")
              st.bar_chart(num_r, color=["#4B5563", "#C8102E", "#9CA3AF"])
            except Exception:
              pass

      else:
        # 对于市场份额等其他单表结构，直接干净展示
        df_clean = df.dropna(how="all").dropna(axis=1, how="all")
        # 修正第一行为列名
        if not df_clean.empty:
          df_clean.columns = df_clean.iloc[0]
          df_clean = df_clean.drop(0).reset_index(drop=True)

        st.dataframe(df_clean, use_container_width=True)

        # 智能匹配图表
        numeric_df = df_clean.set_index(df_clean.columns[0]).select_dtypes(
            include=["number"]
        )
        if not numeric_df.empty:
          if "market share" in sheet_name.lower():
            st.caption("🏢 图表分析：各大运营商市场份额与营收柱状对比")
            st.bar_chart(numeric_df, color=["#C8102E", "#4B5563", "#E05263"])
          else:
            st.caption("📈 图表分析：宏观指标趋势变动")
            st.line_chart(numeric_df, color=["#C8102E", "#4B5563"])

      st.markdown("<br><hr>", unsafe_allow_html=True)

else:
  st.warning("未找到 Gaming.xlsx 文件，请确保它与 app.py 在同一目录下。")

st.sidebar.divider()
st.sidebar.markdown("**Harvest Global Investments**")
st.sidebar.caption("内部投研自动化数据平台")
