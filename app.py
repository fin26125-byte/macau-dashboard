import os
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(
    page_title="嘉实国际固收（仅限内部使用） | 澳门博彩业多维数据看板",
    page_icon="📊",
    layout="wide",
)

st.markdown(
    """
    <style>
    .stApp { background-color: #FFFFFF; color: #1F2937; }
    .harvest-header { background-color: #FFFFFF; padding: 20px 25px; border-left: 6px solid #C8102E; border-bottom: 1px solid #E5E7EB; margin-bottom: 24px; box-shadow: 0 2px 6px rgba(0,0,0,0.04); }
    .harvest-title { color: #C8102E; font-size: 28px; font-weight: 700; margin: 0; }
    .harvest-subtitle { color: #6B7280; font-size: 14px; margin-top: 6px; margin-bottom: 0; }
    [data-testid="stSidebar"] { background-color: #F9FAFB; border-right: 1px solid #E5E7EB; }
    .section-header { color: #111827; font-size: 22px; font-weight: 600; border-bottom: 2px solid #C8102E; padding-bottom: 6px; margin-top: 25px; margin-bottom: 16px; }
    .subsection-title { color: #374151; font-size: 16px; font-weight: 600; margin-top: 15px; margin-bottom: 10px; border-left: 4px solid #C8102E; padding-left: 10px; }
    </style>
""",
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="harvest-header">
        <p class="harvest-title">嘉实国际固收（仅限内部使用）</p>
        <p class="harvest-subtitle">HGI Fixed Income | Finance Xiao</p>
    </div>
""",
    unsafe_allow_html=True,
)


@st.cache_data
def load_raw_sheets():
  if os.path.exists("Gaming.xlsx"):
    try:
      return pd.read_excel("Gaming.xlsx", sheet_name=None, header=None)
    except Exception as e:
      st.error(f"读取 Excel 出错: {e}")
  return {}


HARVEST_PALETTE = [
    "#C8102E",
    "#374151",
    "#E05263",
    "#6B7280",
    "#8B0000",
    "#9CA3AF",
    "#F87171",
]
raw_sheets = load_raw_sheets()

month_order = [
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec",
]

if raw_sheets:
  valid_sheets = {
      k: v for k, v in raw_sheets.items() if not v.dropna(how="all").empty
  }
  sheet_list = list(valid_sheets.keys())

  st.sidebar.markdown("### 📑 投研数据目录")
  view_mode = st.sidebar.radio(
      "页面展示模式：", ["逐个表单详细查看", "全部表单顺序总览"]
  )

  if view_mode == "逐个表单详细查看":
    sel = st.sidebar.selectbox("选择要查看的表单：", sheet_list)
    sheets_to_show = {sel: valid_sheets[sel]}
  else:
    sheets_to_show = valid_sheets

  for sheet_name, raw_df in sheets_to_show.items():
    st.markdown(
        f'<div class="section-header">📊 {sheet_name}</div>',
        unsafe_allow_html=True,
    )

    if "monthly ggr" in sheet_name.lower() or "daily ggr" in sheet_name.lower():
      df_clean = raw_df.dropna(how="all", subset=[0])

      def cc(s_series):
        return [str(c).strip().removesuffix(".0") for c in s_series]

      # 1. 左侧：绝对规模 (A-G列)
      left_df = df_clean.iloc[:, :7].copy()
      left_df.columns = cc(left_df.iloc[0])
      left_df = left_df.iloc[1:].reset_index(drop=True)

      # 过滤掉合计数/全年统计行
      left_df = left_df[
          ~left_df.iloc[:, 0]
          .astype(str)
          .str.contains("Full yr|Ytd|Total|合计", case=False, na=False)
      ]

      # 按标准月份排序
      left_df["_sort"] = pd.Categorical(
          left_df.iloc[:, 0].astype(str).str.strip(),
          categories=month_order,
          ordered=True,
      )
      left_df = (
          left_df.sort_values("_sort").drop(columns=["_sort"]).reset_index(drop=True)
      )

      # 2. 右侧：同比增速 YoY% (I-P列)
      right_df = df_clean.iloc[:, 8:16].copy()
      right_headers = cc(right_df.iloc[0].values)
      right_headers[0] = "Month"
      right_df.columns = right_headers
      right_df = right_df.iloc[1:].reset_index(drop=True)

      # 过滤掉合计数/全年统计行
      right_df = right_df[
          ~right_df["Month"]
          .astype(str)
          .str.contains("Full yr|Ytd|Total|合计", case=False, na=False)
      ]

      # 按标准月份排序
      right_df["_sort"] = pd.Categorical(
          right_df["Month"].astype(str).str.strip(),
          categories=month_order,
          ordered=True,
      )
      right_df = (
          right_df.sort_values("_sort")
          .drop(columns=["_sort"])
          .reset_index(drop=True)
      )

      col1, col2 = st.columns(2)
      with col1:
        st.markdown(
            '<div class="subsection-title">💰 绝对规模明细</div>',
            unsafe_allow_html=True,
        )
        st.dataframe(left_df, use_container_width=True, hide_index=True)
        try:
          t = left_df.set_index(left_df.columns[0]).select_dtypes(
              include=["number"]
          )
          if not t.empty:
            st.line_chart(t)
        except:
          pass

      with col2:
        if not right_df.empty:
          st.markdown(
              '<div class="subsection-title">📈 同比增速明细 (YoY %)</div>',
              unsafe_allow_html=True,
          )
          st.dataframe(right_df, use_container_width=True, hide_index=True)
          try:
            for c in right_df.columns[1:]:
              right_df[c] = pd.to_numeric(right_df[c], errors="coerce")
            t = right_df.set_index(right_df.columns[0]).select_dtypes(
                include=["number"]
            )
            if not t.empty:
              st.bar_chart(t)
          except:
            pass

    elif "market share" in sheet_name.lower():
      g_headers = [
          str(c).strip().removesuffix(".0") for c in raw_df.iloc[0].values
      ]

      # 【已修复】：取索引 1 到 7（精确包含第 1 行 SJM 到第 6 行 MGM China）
      upper_df = raw_df.iloc[1:7].copy()
      upper_df.columns = g_headers
      upper_df = upper_df.dropna(how="all", axis=1).reset_index(drop=True)
      for col in upper_df.columns[1:]:
        upper_df[col] = pd.to_numeric(upper_df[col], errors="coerce")

      st.markdown(
          '<div class="subsection-title">🏢 各运营商绝对营收明细 (US$ mn)</div>',
          unsafe_allow_html=True,
      )
      st.dataframe(upper_df, use_container_width=True, hide_index=True)

      try:
        p_cols = [
            c for c in upper_df.columns[1:] if c not in ["QoQ", "YoY", "MoM"]
        ]
        m_u = upper_df.melt(
            id_vars=[upper_df.columns[0]],
            value_vars=p_cols,
            var_name="周期",
            value_name="GGR",
        )
        fig_u = px.bar(
            m_u,
            x=m_u.columns[0],
            y="GGR",
            color="周期",
            barmode="group",
            color_discrete_sequence=HARVEST_PALETTE,
            title="各大运营商历史 GGR 营收对比",
        )
        fig_u.update_layout(
            paper_bgcolor="#FFFFFF",
            plot_bgcolor="#FFFFFF",
            xaxis_title="",
            height=350,
            margin=dict(t=40, b=20, l=20, r=20),
        )
        st.plotly_chart(fig_u, use_container_width=True)
      except:
        pass

      st.markdown("<br>", unsafe_allow_html=True)

      # 【已修复】：取索引 11 到 17（精确包含份额百分比表格中的 SJM 到 MGM China）
      lower_df = raw_df.iloc[11:17].copy()
      lower_df.columns = g_headers
      lower_df.dropna(how="all", axis=1, inplace=True)
      lower_df.reset_index(drop=True, inplace=True)
      for col in lower_df.columns[1:]:
        lower_df[col] = pd.to_numeric(lower_df[col], errors="coerce")

      st.markdown(
          '<div class="subsection-title">📊 各运营商市场份额占比</div>',
          unsafe_allow_html=True,
      )
      disp_l = lower_df.copy()
      for c in disp_l.columns[1:]:
        if c not in ["QoQ", "YoY", "MoM"]:
          disp_l[c] = disp_l[c].apply(
              lambda x: f"{x*100:.1f}%" if pd.notna(x) else ""
          )

      st.dataframe(disp_l, use_container_width=True, hide_index=True)

      try:
        p_cols = [
            c for c in lower_df.columns[1:] if c not in ["QoQ", "YoY", "MoM"]
        ]
        if p_cols:
          sel_p = st.selectbox(
              "选择查看份额分布的周期：",
              options=p_cols,
              index=len(p_cols) - 1,
              key=f"pie_{sheet_name}",
          )
          p_data = lower_df[[lower_df.columns[0], sel_p]].dropna()
          fig_p = px.pie(
              p_data,
              names=p_data.columns[0],
              values=sel_p,
              hole=0.42,
              color_discrete_sequence=HARVEST_PALETTE,
              title=f"{sel_p} 澳门六大博企 GGR 市场份额占比",
          )
          fig_p.update_traces(textposition="inside", textinfo="label+percent")
          fig_p.update_layout(
              paper_bgcolor="#FFFFFF",
              plot_bgcolor="#FFFFFF",
              height=380,
              margin=dict(t=40, b=20, l=20, r=20),
          )
          st.plotly_chart(fig_p, use_container_width=True)
      except:
        pass

    st.markdown("<br><hr>", unsafe_allow_html=True)

else:
  st.warning("未找到 Gaming.xlsx 文件。")
