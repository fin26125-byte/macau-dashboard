import os
import pandas as pd
import plotly.express as px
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
        margin-bottom: 10px;
        border-left: 4px solid #C8102E;
        padding-left: 10px;
    }
    </style>
""",
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="harvest-header">
        <p class="harvest-title">澳门博彩与旅游行业数据监控看板</p>
        <p class="harvest-subtitle">Fixed Income & Macro Research | 数据源：Gaming.xlsx 投研精准解析</p>
    </div>
""",
    unsafe_allow_html=True,
)


@st.cache_data
def load_raw_sheets():
  file_path = "Gaming.xlsx"
  if os.path.exists(file_path):
    try:
      return pd.read_excel(file_path, sheet_name=None, header=None)
    except Exception as e:
      st.error(f"读取 Excel 文件出错: {e}")
      return {}
  return {}


HARVEST_PALETTE = ["#C8102E", "#374151", "#E05263", "#6B7280", "#8B0000", "#9CA3AF", "#F87171"]

raw_sheets = load_raw_sheets()

if raw_sheets:
  valid_sheets = {name: df for name, df in raw_sheets.items() if not df.dropna(how="all").empty}

  st.sidebar.markdown("### 📑 投研数据目录")
  st.sidebar.caption("投研规范化结构解析")
  sheet_list = list(valid_sheets.keys())

  view_mode = st.sidebar.radio(
      "页面展示模式：", ["逐个表单详细查看", "全部表单顺序总览"]
  )

  if view_mode == "逐个表单详细查看":
    selected_sheet = st.sidebar.selectbox("选择要查看的表单：", sheet_list)
    sheets_to_show = {selected_sheet: valid_sheets[selected_sheet]}
  else:
    sheets_to_show = valid_sheets

  for sheet_name, raw_df in sheets_to_show.items():
    st.markdown(
        f'<div class="section-header">📊 {sheet_name}</div>',
        unsafe_allow_html=True,
    )

    # 1. 宏观宏观趋势表（Monthly GGR / Daily GGR）：左右绝对值与增速切分
    if "monthly ggr" in sheet_name.lower() or "daily ggr" in sheet_name.lower():
      df_clean = raw_df.dropna(how="all").dropna(axis=1, how="all")

      def clean_cols(col_series):
        res = []
        for c in col_series:
          s = str(c).strip()
          if s.endswith(".0"):
            s = s[:-2]
          res.append(s)
        return res

      # 左侧绝对值
      left_df = df_clean.iloc[:, :7].copy()
      left_df.columns = clean_cols(left_df.iloc[0])
      left_df = left_df.iloc[1:].reset_index(drop=True)

      # 右侧增速
      right_df = df_clean.iloc[:, 8:].copy()
      right_df.columns = clean_cols(right_df.iloc[0])
      right_df = right_df.iloc[1:].reset_index(drop=True)

      col1, col2 = st.columns(2)
      with col1:
        st.markdown('<div class="subsection-title">💰 绝对规模明细 (Absolute Value)</div>', unsafe_allow_html=True)
        st.dataframe(left_df, use_container_width=True, hide_index=True)
        try:
          temp = left_df.set_index(left_df.columns[0]).select_dtypes(include=["number"])
          if not temp.empty:
            st.line_chart(temp)
        except Exception:
          pass

      with col2:
        if not right_df.empty:
          st.markdown('<div class="subsection-title">📈 同比增速明细 (YoY Growth)</div>', unsafe_allow_html=True)
          st.dataframe(right_df, use_container_width=True, hide_index=True)
          try:
            temp = right_df.set_index(right_df.columns[0]).select_dtypes(include=["number"])
            if not temp.empty:
              st.bar_chart(temp)
          except Exception:
            pass

    # 2. 市场份额表（Market Share Q / M）：上下精准切块
    elif "market share" in sheet_name.lower():
      # 上半部分：绝对营收表 (行 0 到 8)
      upper_raw = raw_df.iloc[0:9].dropna(how="all", axis=1)
      upper_df = upper_raw.iloc[1:].reset_index(drop=True)
      upper_df.columns = [str(c).strip().replace(".0", "") for c in upper_raw.iloc[0].values]
      for col in upper_df.columns[1:]:
        upper_df[col] = pd.to_numeric(upper_df[col], errors="coerce")

      st.markdown('<div class="subsection-title">🏢 各运营商绝对营收明细 (US$ mn)</div>', unsafe_allow_html=True)
      st.dataframe(upper_df, use_container_width=True, hide_index=True)

      # 柱状图对比
      try:
        chart_u = upper_df[~upper_df.iloc[:, 0].astype(str).str.isin(["Total GGR", "Industry total", "QoQ"])].copy()
        p_cols = [c for c in chart_u.columns[1:] if c not in ["QoQ", "YoY", "MoM"]]
        melted_u = chart_u.melt(id_vars=[chart_u.columns[0]], value_vars=p_cols, var_name="周期", value_name="GGR (US$ mn)")
        fig_u = px.bar(
            melted_u,
            x=melted_u.columns[0],
            y="GGR (US$ mn)",
            color="周期",
            barmode="group",
            color_discrete_sequence=HARVEST_PALETTE,
            title="各大运营商历史 GGR 营收对比",
        )
        fig_u.update_layout(paper_bgcolor="#FFFFFF", plot_bgcolor="#FFFFFF", xaxis_title="", height=350, margin=dict(t=40, b=20, l=20, r=20))
        st.plotly_chart(fig_u, use_container_width=True)
      except Exception:
        pass

      st.markdown("<br>", unsafe_allow_html=True)

      # 下半部分：市场份额占比表 (行 11 到 18)
      lower_raw = raw_df.iloc[11:19].dropna(how="all", axis=1)
      if not lower_raw.empty:
        lower_df = lower_raw.iloc[1:].reset_index(drop=True)
        lower_df.columns = [str(c).strip().replace(".0", "") for c in lower_raw.iloc[0].values]
        for col in lower_df.columns[1:]:
          lower_df[col] = pd.to_numeric(lower_df[col], errors="coerce")

        st.markdown('<div class="subsection-title">📊 各运营商市场份额占比 (Market Share)</div>', unsafe_allow_html=True)

        # 把百分比数值格式化展示更直观
        display_lower = lower_df.copy()
        for c in display_lower.columns[1:]:
          if c not in ["QoQ", "YoY", "MoM"]:
            display_lower[c] = display_lower[c].apply(lambda x: f"{x*100:.1f}%" if pd.notna(x) else "")

        st.dataframe(display_lower, use_container_width=True, hide_index=True)

        # 环形饼图展示
        try:
          period_cols = [c for c in lower_df.columns[1:] if c not in ["QoQ", "YoY", "MoM"]]
          if period_cols:
            selected_period = st.selectbox(
                "选择查看份额分布的周期：",
                options=period_cols,
                index=len(period_cols) - 1,
                key=f"pie_{sheet_name}",
            )
            pie_data = lower_df[[lower_df.columns[0], selected_period]].dropna()
            fig_p = px.pie(
                pie_data,
                names=pie_data.columns[0],
                values=selected_period,
                hole=0.42,
                color_discrete_sequence=HARVEST_PALETTE,
                title=f"{selected_period} 澳门六大博企 GGR 市场份额占比",
            )
            fig_p.update_traces(textposition="inside", textinfo="label+percent")
            fig_p.update_layout(paper_bgcolor="#FFFFFF", plot_bgcolor="#FFFFFF", height=380, margin=dict(t=40, b=20, l=20, r=20))
            st.plotly_chart(fig_p, use_container_width=True)
        except Exception:
          pass

    st.markdown("<br><hr>", unsafe_allow_html=True)

else:
  st.warning("未找到 Gaming.xlsx 文件，请确保它与 app.py 在同一目录下。")

st.sidebar.divider()
st.sidebar.markdown("**Harvest Global Investments**")
st.sidebar.caption("内部投研自动化数据平台")
