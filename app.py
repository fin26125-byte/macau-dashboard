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

# 渲染专属品牌页眉
st.markdown(
    """
    <div class="harvest-header">
        <p class="harvest-title">澳门博彩与旅游行业数据监控看板</p>
        <p class="harvest-subtitle">Fixed Income & Macro Research | 数据源：Gaming.xlsx 智能切表与可视化</p>
    </div>
""",
    unsafe_allow_html=True,
)


# 3. 核心算法：自动识别空列（左右切分）与空行（上下切分），并清洗成标准数据表
def split_blocks_by_empty_lines(raw_df):
  """先按全空列左右切块，再按全空行上下切块，自动提取干净的独立子表"""
  blocks = []

  # 第一步：按全空列切分（左右结构）
  empty_cols = [i for i, col in enumerate(raw_df.columns) if raw_df[col].isna().all()]
  col_bounds = [-1] + empty_cols + [len(raw_df.columns)]

  col_slices = []
  for i in range(len(col_bounds) - 1):
    c_start, c_end = col_bounds[i] + 1, col_bounds[i + 1]
    if c_start < c_end:
      col_slices.append(raw_df.iloc[:, c_start:c_end])

  # 第二步：对每个列块，按全空行切分（上下结构）
  for c_df in col_slices:
    c_df = c_df.reset_index(drop=True)
    empty_rows = [i for i, row in c_df.iterrows() if row.isna().all()]
    row_bounds = [-1] + empty_rows + [len(c_df)]

    for j in range(len(row_bounds) - 1):
      r_start, r_end = row_bounds[j] + 1, row_bounds[j + 1]
      if r_start < r_end:
        sub = c_df.iloc[r_start:r_end].dropna(axis=1, how="all").reset_index(drop=True)
        # 过滤掉纯注释行（例如只有 1 行且包含 Source:）
        if len(sub) <= 1:
          continue
        blocks.append(sub)

  return blocks


def format_clean_table(block_df, inherited_headers=None):
  """提取表头、去掉 .0 后缀、强制转换数字列"""
  df = block_df.copy()

  # 判断第0行是否为纯标题行（除了第0列外，其余列全为空，如 "Total GGR" 或 "Total GGR market share"）
  block_title = None
  if df.iloc[0, 1:].isna().all() and pd.notna(df.iloc[0, 0]):
    block_title = str(df.iloc[0, 0]).strip()
    df = df.iloc[1:].reset_index(drop=True)

  # 如果当前块自带表头（如第一行包含年份或季度），则使用自身第0行；否则继承上一个块的列头（适用于上下分块）
  if inherited_headers is not None and len(inherited_headers) == df.shape[1]:
    # 检查第0行是不是已经数据行（如 SJM）而非表头
    first_val = str(df.iloc[0, 0]).strip()
    if first_val not in ["US$ mn", "(MOPmn)", "(YoY%)"]:
      raw_headers = inherited_headers
      data_df = df.copy()
    else:
      raw_headers = df.iloc[0].values
      data_df = df.iloc[1:].reset_index(drop=True)
  else:
    raw_headers = df.iloc[0].values
    data_df = df.iloc[1:].reset_index(drop=True)

  # 清理列名中的 ".0"
  clean_cols = []
  for idx, col in enumerate(raw_headers):
    col_str = str(col).strip() if pd.notna(col) else f"Col_{idx}"
    if col_str.endswith(".0"):
      col_str = col_str[:-2]
    clean_cols.append(col_str)

  data_df.columns = clean_cols

  # 剔除底部的 Source 注释行
  first_col_name = data_df.columns[0]
  data_df = data_df[~data_df[first_col_name].astype(str).str.startswith("Source:", na=False)]
  data_df = data_df.dropna(how="all").reset_index(drop=True)

  # 强制将第1列之后的所有列转为数字类型（解决之前识别成文本无法画折线图的问题）
  for col in data_df.columns[1:]:
    data_df[col] = pd.to_numeric(data_df[col], errors="coerce")

  return block_title, clean_cols, data_df


@st.cache_data
def load_raw_sheets():
  file_path = "Gaming.xlsx"
  if os.path.exists(file_path):
    try:
      # header=None 原汁原味读入，交给切块算法精准识别
      return pd.read_excel(file_path, sheet_name=None, header=None)
    except Exception as e:
      st.error(f"读取 Excel 文件出错: {e}")
      return {}
  return {}


# 嘉实投研红灰高级配色序列
HARVEST_PALETTE = [
    "#C8102E",  # 嘉实主红
    "#374151",  # 深炭灰
    "#E05263",  # 珊瑚红
    "#6B7280",  # 商务中灰
    "#8B0000",  # 暗酒红
    "#9CA3AF",  # 浅银灰
    "#F87171",  # 柔红
]

raw_sheets = load_raw_sheets()

if raw_sheets:
  valid_sheets = {name: df for name, df in raw_sheets.items() if not df.dropna(how="all").empty}

  st.sidebar.markdown("### 📑 投研数据目录")
  st.sidebar.caption("自动识别上下/左右分表结构")
  sheet_list = list(valid_sheets.keys())

  view_mode = st.sidebar.radio(
      "页面展示模式：", ["逐个表单详细查看", "全部表单顺序总览"]
  )

  sheets_to_show = (
      {st.sidebar.selectbox("选择要查看的表单：", sheet_list): valid_sheets[st.sidebar.selectbox("选择要查看的表单：", sheet_list)]}
      if False
      else valid_sheets
  )
  if view_mode == "逐个表单详细查看":
    selected_sheet = st.sidebar.selectbox("选择要查看的表单：", sheet_list)
    sheets_to_show = {selected_sheet: valid_sheets[selected_sheet]}
  else:
    sheets_to_show = valid_sheets

  # 4. 逐个渲染每个子表单
  for sheet_name, raw_df in sheets_to_show.items():
    st.markdown(
        f'<div class="section-header">📊 {sheet_name}</div>',
        unsafe_allow_html=True,
    )

    blocks = split_blocks_by_empty_lines(raw_df)
    last_headers = None

    # 判断是否是左右双表结构（2个块且原始列数大于10）
    is_side_by_side = len(blocks) == 2 and raw_df.shape[1] > 10
    cols_container = st.columns(2) if is_side_by_side else None

    for idx, block in enumerate(blocks):
      title, current_headers, clean_df = format_clean_table(block, inherited_headers=last_headers)
      last_headers = current_headers

      # 决定渲染容器（左右分栏 vs 上下顺序）
      container = cols_container[idx] if is_side_by_side else st.container()

      with container:
        # 自动生成子标题
        first_col = clean_df.columns[0]
        if title:
          sub_title = title
        elif "(MOPmn)" in first_col:
          sub_title = "💰 绝对规模明细 (MOP mn)"
        elif "(YoY%)" in first_col:
          sub_title = "📈 同比增速明细 (YoY %)"
        else:
          sub_title = f"📋 数据明细表 {idx + 1}"

        st.markdown(f'<div class="subsection-title">{sub_title}</div>', unsafe_allow_html=True)

        # 格式化展示数据表（如果是占比或YoY，自动按百分比展示更直观）
        display_df = clean_df.copy()
        is_share_block = (title and "market share" in title.lower()) or ("(YoY%)" in first_col)
        if is_share_block:
          for c in display_df.columns[1:]:
            if c not in ["QoQ", "YoY", "MoM"]:
              display_df[c] = display_df[c].apply(lambda x: f"{x*100:.1f}%" if pd.notna(x) else "")
            else:
              # 变动百分点或环比格式化
              display_df[c] = display_df[c].apply(lambda x: f"{x:.2f}" if pd.notna(x) else "")
        else:
          for c in display_df.columns[1:]:
            if c in ["QoQ", "YoY", "MoM", "26 vs. 19"]:
              display_df[c] = display_df[c].apply(lambda x: f"{x*100:.1f}%" if pd.notna(x) else "")
            else:
              display_df[c] = display_df[c].apply(lambda x: f"{x:,.0f}" if pd.notna(x) else "")

        st.dataframe(display_df, use_container_width=True, hide_index=True)

        # 5. 智能图表匹配区
        # 剔除汇总行（如 Full yr / Ytd, Industry total, QoQ），防止把曲线拉变形
        exclude_rows = ["Full yr / Ytd", "Industry total", "QoQ"]
        chart_df = clean_df[~clean_df[first_col].astype(str).isin(exclude_rows)].copy()

        # 情况 A：如果是 Market Share 占比表 -> 用嘉实红灰配色饼图（环形图）展示！
        if title and "market share" in title.lower():
          period_cols = [c for c in chart_df.columns[1:] if c not in ["QoQ", "YoY", "MoM"]]
          if period_cols:
            # 默认选中最新一期（如 3Q26 或 Sep-26），支持下拉切换任意一期
            selected_period = st.selectbox(
                "选择查看份额分布的周期：",
                options=period_cols,
                index=len(period_cols) - 1,
                key=f"pie_{sheet_name}_{idx}",
            )
            pie_data = chart_df[[first_col, selected_period]].dropna()
            fig = px.pie(
                pie_data,
                names=first_col,
                values=selected_period,
                hole=0.42,
                color_discrete_sequence=HARVEST_PALETTE,
                title=f"{selected_period} 澳门六大博企 GGR 市场份额占比",
            )
            fig.update_traces(
                textposition="inside",
                textinfo="label+percent",
                hovertemplate="<b>%{label}</b><br>市场份额: %{percent}<extra></extra>",
            )
            fig.update_layout(
                paper_bgcolor="#FFFFFF",
                plot_bgcolor="#FFFFFF",
                font=dict(color="#1F2937"),
                margin=dict(t=45, b=20, l=20, r=20),
                height=380,
            )
            st.plotly_chart(fig, use_container_width=True)

        # 情况 B：如果是运营商绝对营收表（上方块） -> 分组柱状图对比各博企表现
        elif "market share" in sheet_name.lower():
          period_cols = [c for c in chart_df.columns[1:] if c not in ["QoQ", "YoY", "MoM"]]
          if period_cols:
            melted = chart_df.melt(id_vars=[first_col], value_vars=period_cols, var_name="周期", value_name="GGR (US$ mn)")
            fig = px.bar(
                melted,
                x=first_col,
                y="GGR (US$ mn)",
                color="周期",
                barmode="group",
                color_discrete_sequence=HARVEST_PALETTE,
                title="各运营商历史 GGR 营收对比 (US$ mn)",
            )
            fig.update_layout(
                paper_bgcolor="#FFFFFF",
                plot_bgcolor="#FFFFFF",
                xaxis_title="",
                margin=dict(t=45, b=20, l=20, r=20),
                height=360,
            )
            st.plotly_chart(fig, use_container_width=True)

        # 情况 C：月度/日均 GGR 趋势或同比增速 -> 折线图（自动过滤极端异常值如2023低基数暴涨40倍，保留清晰曲线）
        else:
          year_cols = [c for c in chart_df.columns[1:] if c.isdigit()]
          if year_cols:
            melted = chart_df.melt(id_vars=[first_col], value_vars=year_cols, var_name="年份", value_name="数值")
            fig = px.line(
                melted,
                x=first_col,
                y="数值",
                color="年份",
                markers=True,
                color_discrete_sequence=HARVEST_PALETTE,
                title=f"{sub_title} - 多年度月度趋势曲线",
            )
            if "(YoY%)" in first_col:
              fig.update_yaxes(tickformat=".0%")
            fig.update_layout(
                paper_bgcolor="#FFFFFF",
                plot_bgcolor="#FFFFFF",
                xaxis_title="",
                yaxis_title="",
                hovermode="x unified",
                margin=dict(t=45, b=20, l=20, r=20),
                height=360,
            )
            st.plotly_chart(fig, use_container_width=True)

    st.markdown("<br><hr>", unsafe_allow_html=True)

else:
  st.warning("未找到 Gaming.xlsx 文件，请确保它与 app.py 在同一目录下。")

st.sidebar.divider()
st.sidebar.markdown("**Harvest Global Investments**")
st.sidebar.caption("内部投研自动化数据平台")
