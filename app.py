import os
import pandas as pd
import streamlit as st

# 1. 页面基本配置
st.set_page_config(
    page_title="澳门博彩业多维数据看板", page_icon="🎰", layout="wide"
)

st.title("🎰 澳门博彩业多维度数据监控看板")
st.markdown("本看板按 Excel 子表单顺序逐个展示，并自动匹配相应的可视化图表。")


# 2. 读取 Excel 中的所有 Sheet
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
  # 过滤掉空白的 Sheet (例如 Sheet1)
  valid_sheets = {
      name: df for name, df in sheets_dict.items() if not df.empty
  }

  if not valid_sheets:
    st.warning("Excel 中没有发现有效的数据表。")
  else:
    # 侧边栏导航：允许按顺序逐个查看，或总览查看
    st.sidebar.header("🗂️ 报表目录 (按 Sheet 顺序)")
    sheet_list = list(valid_sheets.keys())

    # 选项：支持“逐个展示（按顺序）”或“全部平铺展示”
    view_mode = st.sidebar.radio(
        "选择展示模式：", ["逐个表单详细查看", "全部表单顺序总览"]
    )

    if view_mode == "逐个表单详细查看":
      selected_sheet = st.sidebar.selectbox(
          "请选择要查看的子表单：", sheet_list
      )
      sheets_to_show = {selected_sheet: valid_sheets[selected_sheet]}
    else:
      sheets_to_show = valid_sheets

    # 3. 逐个渲染每个子表单及其可视化
    for sheet_name, df in sheets_to_show.items():
      st.markdown(f"---")
      st.header(f"📊 子表单: {sheet_name}")

      # 展示原始数据表格（折叠或直接展示）
      with st.expander(
          f"点击展开查看【{sheet_name}】的原始数据表", expanded=False
      ):
        st.dataframe(df, use_container_width=True)

      # 针对不同表单类型，智能选择合适的可视化方式
      if "Monthly GGR" in sheet_name or "Daily GGR" in sheet_name:
        st.subheader("📈 趋势与变动分析")
        st.info(
            "提示：此类表单记录了时间序列数据，展示多年度走势对比。"
        )
        # 尝试绘制折线图（假设第一列是月份/时间）
        try:
          # 清理或转置以适应画图（视具体表头而定）
          st.line_chart(df.select_dtypes(include=["number"]))
        except Exception:
          st.write("该表单数据结构暂不支持自动折线图，请参考上方明细表。")

      elif "Market Share" in sheet_name:
        st.subheader("🏢 运营商市场表现与份额对比")
        st.info("提示：此类表单展示各大博企的营收及市场份额变动。")
        try:
          st.bar_chart(df.select_dtypes(include=["number"]))
        except Exception:
          st.write("请参考上方明细表查看各博企份额。")

      else:
        st.subheader("📉 数据可视化展示")
        try:
          st.bar_chart(df.select_dtypes(include=["number"]))
        except Exception:
          pass

else:
  st.warning("未找到 Gaming.xlsx 文件，请确保它与 app.py 在同一目录下。")
