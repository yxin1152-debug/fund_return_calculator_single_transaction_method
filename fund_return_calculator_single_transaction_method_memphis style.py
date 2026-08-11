import io
import json
import os
from datetime import datetime, date

import akshare as ak
import pandas as pd
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor

# ==========================================
# 1. 页面配置与视觉样式注入
# ==========================================
st.set_page_config(
    page_title="基金定投收益率计算与持仓分析",
    page_icon="📊",
    layout="wide"
)

MEMPHIS_CSS = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;700&display=swap');

    .stApp {
        background-color: #FFF9E6;
        font-family: 'Space Grotesk', 'PingFang SC', sans-serif;
        color: #121212;
    }

    h1, h2, h3 {
        font-weight: 700 !important;
        color: #121212 !important;
        text-transform: uppercase;
        letter-spacing: -0.5px;
    }

    div[data-testid="stMetricValue"], .memphis-card {
        background-color: #FFFFFF;
        border: 3.5px solid #121212;
        box-shadow: 6px 6px 0px #121212;
        border-radius: 12px;
        padding: 18px;
        transition: all 0.1s ease;
    }

    div[data-testid="stMetric"] {
        background: #FFD166;
        border: 3.5px solid #121212;
        box-shadow: 6px 6px 0px #121212;
        border-radius: 12px;
        padding: 12px 20px;
    }

    .stButton > button, .stDownloadButton > button {
        background-color: #FF477E !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        font-size: 16px !important;
        border: 3.5px solid #121212 !important;
        box-shadow: 5px 5px 0px #121212 !important;
        border-radius: 10px !important;
        padding: 10px 24px !important;
        transition: transform 0.1s ease, box-shadow 0.1s ease;
    }

    .stButton > button:hover, .stDownloadButton > button:hover {
        transform: translate(-2px, -2px);
        box-shadow: 7px 7px 0px #121212 !important;
        background-color: #FF0055 !important;
    }

    .stButton > button:active, .stDownloadButton > button:active {
        transform: translate(2px, 2px);
        box-shadow: 2px 2px 0px #121212 !important;
    }

    .stDataFrame {
        border: 3.5px solid #121212;
        box-shadow: 8px 8px 0px #121212;
        border-radius: 10px;
        background-color: #FFFFFF;
        overflow: hidden;
    }

    section[data-testid="stSidebar"] {
        background-color: #4EA8DE;
        border-right: 4px solid #121212;
    }

    section[data-testid="stSidebar"] .stMarkdown, section[data-testid="stSidebar"] label {
        color: #121212 !important;
        font-weight: 700;
    }

    .stAlert {
        border: 3px solid #121212 !important;
        box-shadow: 5px 5px 0px #121212 !important;
        border-radius: 8px !important;
    }
</style>
"""
st.markdown(MEMPHIS_CSS, unsafe_allow_html=True)

# ==========================================
# 2. 本地 JSON 读写与数据导出辅助函数
# ==========================================
DEFAULT_SAVE_PATH = "./sip_records.json"


def save_records_to_json(df: pd.DataFrame, file_path: str) -> tuple[bool, str]:
    """保存当前交易记录至指定的 JSON 文件路径"""
    try:
        dir_name = os.path.dirname(file_path)
        if dir_name and not os.path.exists(dir_name):
            os.makedirs(dir_name, exist_ok=True)

        data_to_save = df.to_dict(orient="records")
        with open(file_path, "w", encoding="utf-8") as f:
            json.dump(data_to_save, f, ensure_ascii=False, indent=4)
        return True, f"数据已成功保存至本地：{file_path}"
    except Exception as e:
        return False, f"保存 JSON 文件失败: {str(e)}"


def load_records_from_json(file_path: str) -> pd.DataFrame:
    """从指定 JSON 文件路径加载交易记录"""
    if os.path.exists(file_path):
        try:
            with open(file_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            df = pd.DataFrame(data)
            if not df.empty:
                df['基金代码'] = df['基金代码'].astype(str).str.zfill(6)
            return df
        except Exception:
            pass
    return pd.DataFrame(columns=[
        '基金代码', '申购日期', '申购金额', '买入净值', '确认份额', '确认费用',
        '最新净值', '是否赎回', '赎回净值', '赎回日期', '赎回份额', '赎回金额'
    ])


def export_raw_records_to_csv(df: pd.DataFrame) -> bytes:
    """导出原始定投记录为 CSV 格式 (UTF-8 with BOM)"""
    return df.to_csv(index=False, encoding='utf-8-sig').encode('utf-8-sig')


# 清空确认对话框弹窗
@st.dialog("⚠️ 确定要清空本地 JSON 数据吗？")
def clear_json_dialog():
    st.warning("此操作将清空内存中的所有记录，并永久删除本地 JSON 文件！无法恢复。")
    c1, c2 = st.columns(2)
    with c1:
        if st.button("🔥 确认清空", use_container_width=True):
            # 1. 清空 Session State
            empty_df = pd.DataFrame(columns=[
                '基金代码', '申购日期', '申购金额', '买入净值', '确认份额', '确认费用',
                '最新净值', '是否赎回', '赎回净值', '赎回日期', '赎回份额', '赎回金额'
            ])
            st.session_state["sip_records"] = empty_df
            st.session_state["last_processed_file"] = None

            # 2. 删除物理 JSON 文件
            file_path = st.session_state.get("custom_save_path", DEFAULT_SAVE_PATH)
            if os.path.exists(file_path):
                try:
                    os.remove(file_path)
                    st.toast("✅ 本地 JSON 文件已删除！")
                except Exception as e:
                    st.toast(f"❌ 删除物理文件失败: {str(e)}")

            st.rerun()
    with c2:
        if st.button("取消", use_container_width=True):
            st.rerun()


# ==========================================
# 3. AKShare 数据获取与缓存机制
# ==========================================
@st.cache_data(ttl=3600, show_spinner="正在从接口获取基金最新净值...")
def get_fund_nav(fund_code: str):
    try:
        fund_code = str(fund_code).zfill(6)

        try:
            df_nav = ak.fund_open_fund_info_em(symbol=fund_code, indicator="单位净值走势")
        except TypeError:
            df_nav = ak.fund_open_fund_info_em(fund=fund_code, indicator="单位净值走势")

        if df_nav is None or df_nav.empty:
            return None, None, None

        latest_row = df_nav.iloc[-1]
        latest_date = pd.to_datetime(latest_row['净值日期']).strftime('%Y-%m-%d')
        unit_nav = float(latest_row['单位净值'])

        try:
            try:
                df_cum = ak.fund_open_fund_info_em(symbol=fund_code, indicator="累计净值走势")
            except TypeError:
                df_cum = ak.fund_open_fund_info_em(fund=fund_code, indicator="累计净值走势")
            cum_nav = float(df_cum.iloc[-1]['累计净值'])
        except Exception:
            cum_nav = unit_nav

        return unit_nav, cum_nav, latest_date
    except Exception as e:
        st.error(f"获取基金 [{fund_code}] 净值失败: {str(e)}")
        return None, None, None


# ==========================================
# 4. 核心计算逻辑：收益率与年化计算
# ==========================================
def calculate_sip_performance(df: pd.DataFrame) -> pd.DataFrame:
    calc_df = df.copy()

    unique_codes = calc_df['基金代码'].astype(str).str.zfill(6).unique()
    nav_map = {}

    for code in unique_codes:
        u_nav, c_nav, nav_date = get_fund_nav(code)
        nav_map[code] = {
            'unit_nav': u_nav,
            'cum_nav': c_nav,
            'nav_date': nav_date
        }

    results = []
    today_str = datetime.now().strftime('%Y-%m-%d')

    for idx, row in calc_df.iterrows():
        code = str(row['基金代码']).zfill(6)
        sub_date = pd.to_datetime(row['申购日期'])
        sub_amount = float(row['申购金额'])
        buy_nav = float(row['买入净值'])
        shares = float(row['确认份额'])
        fee = float(row['确认费用'])
        is_redeemed = bool(row['是否赎回'])

        manual_latest_nav = float(row['最新净值']) if pd.notna(row.get('最新净值')) and float(
            row.get('最新净值', 0)) > 0 else None
        manual_red_nav = float(row['赎回净值']) if pd.notna(row.get('赎回净值')) and float(
            row.get('赎回净值', 0)) > 0 else None

        used_nav = None
        nav_source = ""

        if is_redeemed:
            red_date = pd.to_datetime(row['赎回日期']) if pd.notna(row.get('赎回日期')) and row.get(
                '赎回日期') != "" else sub_date
            red_shares = float(row['赎回份额']) if pd.notna(row.get('赎回份额')) and float(
                row.get('赎回份额', 0)) > 0 else shares

            if manual_red_nav is not None:
                used_nav = manual_red_nav
                red_amount = red_shares * used_nav
                nav_source = "手工赎回净值"
            else:
                red_amount = float(row['赎回金额']) if pd.notna(row.get('赎回金额')) else 0.0
                used_nav = (red_amount / red_shares) if red_shares > 0 else 0.0
                nav_source = "赎回金额倒推"

            eval_date = red_date
            current_val = red_amount
        else:
            red_date = None
            red_shares = 0.0
            red_amount = 0.0

            nav_info = nav_map.get(code, {})
            ak_unit_nav = nav_info.get('unit_nav')

            if manual_latest_nav is not None:
                used_nav = manual_latest_nav
                nav_source = "手工最新净值"
                eval_date = pd.to_datetime(today_str)
            elif ak_unit_nav is not None:
                used_nav = ak_unit_nav
                nav_source = "AKShare最新净值"
                eval_date = pd.to_datetime(nav_info.get('nav_date', today_str))
            else:
                used_nav = buy_nav
                nav_source = "保底买入净值"
                eval_date = pd.to_datetime(today_str)

            current_val = shares * used_nav

        total_cost = sub_amount + fee
        cum_profit = current_val - total_cost

        cum_return_rate = (cum_profit / total_cost) if total_cost > 0 else 0.0
        holding_days = max((eval_date - sub_date).days, 1)

        if cum_return_rate > -1:
            annualized_return_rate = ((1 + cum_return_rate) ** (365.0 / holding_days)) - 1
        else:
            annualized_return_rate = -1.0

        results.append({
            '基金代码': code,
            '申购日期': sub_date.strftime('%Y-%m-%d'),
            '申购金额': sub_amount,
            '买入净值': buy_nav,
            '确认份额': shares,
            '确认费用': fee,
            '最新净值': used_nav if not is_redeemed else "-",
            '赎回净值': used_nav if is_redeemed else "-",
            '净值来源': nav_source,
            '赎回日期': red_date.strftime('%Y-%m-%d') if red_date and not pd.isna(red_date) else "-",
            '赎回份额': red_shares if is_redeemed else 0.0,
            '赎回金额': red_amount if is_redeemed else 0.0,
            '期末评估价值': current_val,
            '累计收益': round(cum_profit, 2),
            '累计收益率': cum_return_rate,
            '年化收益率': annualized_return_rate,
            '是否赎回': "是" if is_redeemed else "否"
        })

    return pd.DataFrame(results)


# ==========================================
# 5. 生成数据模板与 Word 报告
# ==========================================
def generate_excel_template() -> bytes:
    template_data = {
        '基金代码': ['000001', '110011'],
        '申购日期': ['2023-01-15', '2023-06-20'],
        '申购金额': [1000.0, 2000.0],
        '买入净值': [1.2500, 2.1000],
        '确认份额': [798.40, 950.00],
        '确认费用': [2.0, 5.0],
        '最新净值': [1.3500, 0.0],
        '是否赎回': [False, True],
        '赎回净值': [0.0, 2.3684],
        '赎回日期': ['', '2024-01-10'],
        '赎回份额': [0.0, 950.00],
        '赎回金额': [0.0, 2250.00]
    }
    df_tpl = pd.DataFrame(template_data)
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_tpl.to_excel(writer, index=False, sheet_name='定投记录模板')
    return output.getvalue()


def export_raw_records_to_excel(df: pd.DataFrame) -> bytes:
    export_df = df.copy()
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        export_df.to_excel(writer, index=False, sheet_name='定投原始记录')
    return output.getvalue()


def generate_docx_report(df_res: pd.DataFrame) -> bytes:
    doc = Document()
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    title = doc.add_heading('基金定投持仓与收益分析报告', level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.style.font.name = 'Arial'
    title.style.font.size = Pt(22)
    title.style.font.color.rgb = RGBColor(18, 18, 18)

    p_sub = doc.add_paragraph(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    p_sub.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sub.style.font.size = Pt(9)

    total_invest = df_res['申购金额'].sum() + df_res['确认费用'].sum()
    total_profit = df_res['累计收益'].sum()
    avg_cum_return = (total_profit / total_invest) if total_invest > 0 else 0
    active_count = len(df_res[df_res['是否赎回'] == '否'])

    doc.add_heading('一、持仓总览', level=1)
    summary_table = doc.add_table(rows=2, cols=4)
    summary_table.style = 'Table Grid'

    headers = ['累计投入总额', '累计总收益', '综合累计收益率', '持有中笔数']
    values = [f"¥{total_invest:,.2f}", f"¥{total_profit:,.2f}", f"{avg_cum_return:.2%}", f"{active_count} 笔"]

    for i, h in enumerate(headers):
        cell = summary_table.cell(0, i)
        cell.text = h
        shading = parse_xml(r'<w:shd {} w:fill="FFD166"/>'.format(nsdecls('w')))
        cell._tc.get_or_add_tcPr().append(shading)
        cell.paragraphs[0].runs[0].font.bold = True

    for i, v in enumerate(values):
        summary_table.cell(1, i).text = v

    doc.add_paragraph().paragraph_format.space_after = Pt(12)
    doc.add_heading('二、逐笔定投明细', level=1)

    detail_cols = ['基金代码', '申购日期', '申购金额', '结算净值', '累计收益', '累计收益率', '年化收益率', '状态']
    table = doc.add_table(rows=1, cols=len(detail_cols))
    table.style = 'Table Grid'

    hdr_cells = table.rows[0].cells
    for i, col_name in enumerate(detail_cols):
        hdr_cells[i].text = col_name
        shading = parse_xml(r'<w:shd {} w:fill="4EA8DE"/>'.format(nsdecls('w')))
        hdr_cells[i]._tc.get_or_add_tcPr().append(shading)
        hdr_cells[i].paragraphs[0].runs[0].font.bold = True
        hdr_cells[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)

    for _, row in df_res.iterrows():
        row_cells = table.add_row().cells
        row_cells[0].text = str(row['基金代码'])
        row_cells[1].text = str(row['申购日期'])
        row_cells[2].text = f"¥{row['申购金额']:,.2f}"

        nav_val = row['赎回净值'] if row['是否赎回'] == '是' else row['最新净值']
        nav_str = f"{nav_val:.4f}" if isinstance(nav_val, (int, float)) else str(nav_val)
        row_cells[3].text = nav_str

        row_cells[4].text = f"¥{row['累计收益']:,.2f}"
        row_cells[5].text = f"{row['累计收益率']:.2%}"
        row_cells[6].text = f"{row['年化收益率']:.2%}"
        row_cells[7].text = "已赎回" if row['是否赎回'] == '是' else "持仓中"

    doc.add_paragraph().paragraph_format.space_before = Pt(16)
    p_footer = doc.add_paragraph(
        "注：年化收益率按实际持有天数以复利公式 (1+R)^(365/D)-1 计算。未赎回计算参考最新净值，已赎回计算参考赎回净值。")
    p_footer.style.font.size = Pt(8)
    p_footer.style.font.italic = True

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()


# ==========================================
# 6. Streamlit 界面构建 (主程序)
# ==========================================
def main():
    st.markdown("<h1 style='text-align: center; color: #121212;'>⚡ 基金定投收益率计算与持仓分析</h1>",
                unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; font-weight: bold; color: #FF477E;'>逐笔精准年化与实时净值穿透</p>",
                unsafe_allow_html=True)
    st.divider()

    # 初始化配置：保存路径
    if "custom_save_path" not in st.session_state:
        st.session_state["custom_save_path"] = DEFAULT_SAVE_PATH

    # 初始化数据：尝试从本地 JSON 自动加载，实现下次打开程序直接复用
    if "sip_records" not in st.session_state:
        st.session_state["sip_records"] = load_records_from_json(st.session_state["custom_save_path"])

    # 侧边栏：数据管理（导入模板、文件导出、上传文件与手动录入）
    with st.sidebar:
        st.markdown("### 🛠️ 数据管理中心")

        # 1. 下载模板
        template_bytes = generate_excel_template()
        st.download_button(
            label="📥 下载标准数据模板 (.xlsx)",
            data=template_bytes,
            file_name="基金定投导入模板.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

        st.write("---")

        # 2. 上传数据文件 (支持 Excel 及 CSV)
        st.markdown("#### 📤 上传数据文件 (.xlsx/.csv)")
        uploaded_file = st.file_uploader("支持上传 Excel 或 CSV 文件", type=["xlsx", "xls", "csv"])

        if uploaded_file is not None:
            # 生成文件唯一标识
            file_id = f"{uploaded_file.name}_{uploaded_file.size}"

            # 仅当该文件尚未被追加处理过时才执行导入
            if st.session_state.get("last_processed_file") != file_id:
                try:
                    if uploaded_file.name.endswith('.csv'):
                        df_up = pd.read_csv(uploaded_file, dtype={'基金代码': str})
                    else:
                        df_up = pd.read_excel(uploaded_file, dtype={'基金代码': str})

                    required_cols = ['基金代码', '申购日期', '申购金额', '买入净值', '确认份额', '确认费用', '是否赎回']
                    missing_cols = [c for c in required_cols if c not in df_up.columns]

                    if not missing_cols:
                        for col in ['最新净值', '赎回净值', '赎回日期', '赎回份额', '赎回金额']:
                            if col not in df_up.columns:
                                df_up[col] = None

                        df_up['基金代码'] = df_up['基金代码'].astype(str).str.zfill(6)
                        st.session_state["sip_records"] = pd.concat([st.session_state["sip_records"], df_up],
                                                                    ignore_index=True)
                        # 记录当前已处理的文件标识，防止刷新时重复追加
                        st.session_state["last_processed_file"] = file_id
                        st.success("文件数据导入成功！")
                    else:
                        st.error(f"文件缺少必要列: {', '.join(missing_cols)}")
                except Exception as e:
                    st.error(f"解析文件出错: {str(e)}")
        else:
            # 当用户清空文件上传组件时，同步重置标识
            st.session_state["last_processed_file"] = None

        st.write("---")

        # 3. 手工新增数据表单
        st.markdown("#### ✍️ 手工新增定投笔数")
        with st.form("manual_input_form", clear_on_submit=True):
            m_code = st.text_input("基金代码", value="000001", max_chars=6)
            m_sub_date = st.date_input("申购日期", value=date.today())
            m_amount = st.number_input("申购金额 (元)", min_value=0.0, value=1000.0, step=100.0)
            m_buy_nav = st.number_input("买入净值", min_value=0.0001, value=1.0000, step=0.0001, format="%.4f")
            m_shares = st.number_input("确认份额", min_value=0.0, value=990.0, step=10.0)
            m_fee = st.number_input("确认费用 (元)", min_value=0.0, value=1.0, step=0.5)

            m_latest_nav = st.number_input("最新净值 (可选, 留0则通过接口获取)", min_value=0.0, value=0.0, step=0.0001,
                                           format="%.4f")
            m_is_redeemed = st.checkbox("该笔交易已赎回", value=False)

            m_red_date, m_red_shares, m_red_amount, m_red_nav = None, 0.0, 0.0, 0.0
            if m_is_redeemed:
                m_red_date = st.date_input("赎回日期", value=date.today())
                m_red_shares = st.number_input("赎回份额", min_value=0.0, value=m_shares, step=10.0)
                m_red_nav = st.number_input("赎回净值", min_value=0.0, value=1.1111, step=0.0001, format="%.4f")
                m_red_amount = st.number_input("赎回金额 (元, 若上面填了赎回净值将以此自动计算)", min_value=0.0,
                                               value=1100.0, step=50.0)

            btn_submit = st.form_submit_button("➕ 添加交易记录")

            if btn_submit:
                new_row = {
                    '基金代码': str(m_code).zfill(6),
                    '申购日期': m_sub_date.strftime('%Y-%m-%d'),
                    '申购金额': m_amount,
                    '买入净值': m_buy_nav,
                    '确认份额': m_shares,
                    '确认费用': m_fee,
                    '最新净值': m_latest_nav if m_latest_nav > 0 else None,
                    '是否赎回': m_is_redeemed,
                    '赎回净值': m_red_nav if (m_is_redeemed and m_red_nav > 0) else None,
                    '赎回日期': m_red_date.strftime('%Y-%m-%d') if m_red_date else "",
                    '赎回份额': m_red_shares,
                    '赎回金额': m_red_amount
                }
                st.session_state["sip_records"] = pd.concat([st.session_state["sip_records"], pd.DataFrame([new_row])],
                                                            ignore_index=True)
                st.success("已成功添加该笔定投记录！")

        # 一键清空本地 JSON 与内存数据（含对话框确认）
        if not st.session_state["sip_records"].empty or os.path.exists(st.session_state["custom_save_path"]):
            if st.button("🗑️ 清空所有数据及本地 JSON", use_container_width=True):
                clear_json_dialog()

    # 主界面选项卡划分：持仓分析 VS 保存设置与记录导出
    tab_analysis, tab_storage = st.tabs(["📊 持仓分析与计算", "💾 保存设置与记录导出"])

    # 选项卡 1: 持仓分析
    with tab_analysis:
        df_current = st.session_state["sip_records"]

        if not df_current.empty:
            try:
                with st.spinner("正在计算持仓收益率与行情匹配..."):
                    df_result = calculate_sip_performance(df_current)

                # --- 核心指标显示区域 ---
                col1, col2, col3, col4 = st.columns(4)

                total_invest = df_result['申购金额'].sum() + df_result['确认费用'].sum()
                total_profit = df_result['累计收益'].sum()
                overall_rate = (total_profit / total_invest) if total_invest > 0 else 0.0
                avg_annual_rate = df_result['年化收益率'].mean()

                with col1:
                    st.metric("💰 投入总成本", f"¥{total_invest:,.2f}")
                with col2:
                    st.metric("📈 累计总收益", f"¥{total_profit:,.2f}", delta=f"{overall_rate:.2%}")
                with col3:
                    st.metric("🎯 整体累计收益率", f"{overall_rate:.2%}")
                with col4:
                    st.metric("🔥 平均笔年化收益率", f"{avg_annual_rate:.2%}")

                st.write("")

                # --- 逐笔记录数据表格与勾选交互 ---
                st.markdown("### 📋 逐笔定投明细与勾选管理")
                st.caption("💡 勾选每条记录最左侧的【选择】复选框，即可直接在下方对选中记录进行集中修改或删除。")

                formatted_df = df_result.copy()
                formatted_df.insert(0, "选择", False)

                formatted_df['申购金额'] = formatted_df['申购金额'].apply(lambda x: f"¥{x:,.2f}")
                formatted_df['确认费用'] = formatted_df['确认费用'].apply(lambda x: f"¥{x:,.2f}")
                formatted_df['最新净值'] = formatted_df['最新净值'].apply(
                    lambda x: f"{x:.4f}" if isinstance(x, (int, float)) else str(x))
                formatted_df['赎回净值'] = formatted_df['赎回净值'].apply(
                    lambda x: f"{x:.4f}" if isinstance(x, (int, float)) else str(x))
                formatted_df['赎回金额'] = formatted_df['赎回金额'].apply(lambda x: f"¥{x:,.2f}" if x > 0 else "-")
                formatted_df['累计收益'] = formatted_df['累计收益'].apply(lambda x: f"¥{x:,.2f}")
                formatted_df['累计收益率'] = formatted_df['累计收益率'].apply(lambda x: f"{x:.2%}")
                formatted_df['年化收益率'] = formatted_df['年化收益率'].apply(lambda x: f"{x:.2%}")

                display_cols = [
                    '选择', '基金代码', '申购日期', '申购金额', '买入净值', '确认份额', '确认费用',
                    '是否赎回', '最新净值', '赎回净值', '净值来源', '赎回日期', '赎回金额',
                    '累计收益', '累计收益率', '年化收益率'
                ]

                # 使用 st.data_editor 在表格首列嵌入原生勾选框
                edited_df = st.data_editor(
                    formatted_df[display_cols],
                    column_config={
                        "选择": st.column_config.CheckboxColumn(
                            "选择",
                            help="勾选以删除或修改该笔记录",
                            default=False
                        )
                    },
                    disabled=[c for c in display_cols if c != "选择"],
                    hide_index=False,
                    use_container_width=True,
                    key="sip_table_editor"
                )

                # 获取已被勾选记录的行索引
                selected_indices = edited_df[edited_df['选择']].index.tolist()

                # --- 选中记录的操作面板 ---
                st.write("---")
                if selected_indices:
                    st.markdown(f"### 🎯 已选中 {len(selected_indices)} 笔交易记录")

                    btn_del_col, _ = st.columns([1, 2])
                    with btn_del_col:
                        if st.button(f"🗑️ 删除选中的 {len(selected_indices)} 笔记录", type="primary",
                                     use_container_width=True):
                            st.session_state["sip_records"] = st.session_state["sip_records"].drop(
                                index=selected_indices).reset_index(drop=True)
                            st.success(f"已成功删除选中的 {len(selected_indices)} 笔记录！")
                            st.rerun()

                    if len(selected_indices) == 1:
                        selected_idx = selected_indices[0]
                        target_row = st.session_state["sip_records"].iloc[selected_idx]

                        with st.expander(
                                f"🛠️ 修改选中记录 (第 {selected_idx + 1} 笔: {target_row['基金代码']} | 申购日期 {target_row['申购日期']})",
                                expanded=True):
                            with st.form(f"edit_form_selected_{selected_idx}"):
                                e_code = st.text_input("基金代码", value=str(target_row['基金代码']).zfill(6),
                                                       max_chars=6)

                                try:
                                    default_sub_date = pd.to_datetime(target_row['申购日期']).date()
                                except Exception:
                                    default_sub_date = date.today()

                                e_sub_date = st.date_input("申购日期", value=default_sub_date)
                                e_amount = st.number_input("申购金额 (元)", min_value=0.0,
                                                           value=float(target_row['申购金额']),
                                                           step=100.0)
                                e_buy_nav = st.number_input("买入净值", min_value=0.0001,
                                                            value=float(target_row['买入净值']), step=0.0001,
                                                            format="%.4f")
                                e_shares = st.number_input("确认份额", min_value=0.0,
                                                           value=float(target_row['确认份额']),
                                                           step=10.0)
                                e_fee = st.number_input("确认费用 (元)", min_value=0.0,
                                                        value=float(target_row['确认费用']),
                                                        step=0.5)

                                e_latest_nav = st.number_input("最新净值 (可选, 留0则通过接口获取)", min_value=0.0,
                                                               value=float(
                                                                   target_row['最新净值']) if pd.notna(
                                                                   target_row.get('最新净值')) and float(
                                                                   target_row.get('最新净值', 0)) > 0 else 0.0,
                                                               step=0.0001, format="%.4f")

                                e_is_redeemed = st.checkbox("该笔交易已赎回", value=bool(target_row['是否赎回']))

                                try:
                                    default_red_date = pd.to_datetime(
                                        target_row['赎回日期']).date() if pd.notna(
                                        target_row.get('赎回日期')) and str(
                                        target_row.get('赎回日期')).strip() != "" else date.today()
                                except Exception:
                                    default_red_date = date.today()

                                e_red_date = st.date_input("赎回日期",
                                                           value=default_red_date) if e_is_redeemed else None
                                e_red_shares = st.number_input("赎回份额", min_value=0.0, value=float(
                                    target_row['赎回份额']) if e_is_redeemed and pd.notna(
                                    target_row.get('赎回份额')) else e_shares, step=10.0) if e_is_redeemed else 0.0
                                e_red_nav = st.number_input("赎回净值", min_value=0.0, value=float(
                                    target_row['赎回净值']) if e_is_redeemed and pd.notna(
                                    target_row.get('赎回净值')) else 0.0, step=0.0001,
                                                            format="%.4f") if e_is_redeemed else 0.0
                                e_red_amount = st.number_input("赎回金额 (元)", min_value=0.0, value=float(
                                    target_row['赎回金额']) if e_is_redeemed and pd.notna(
                                    target_row.get('赎回金额')) else 0.0, step=50.0) if e_is_redeemed else 0.0

                                btn_update = st.form_submit_button("💾 保存更新此笔记录")

                                if btn_update:
                                    updated_row = {
                                        '基金代码': str(e_code).zfill(6),
                                        '申购日期': e_sub_date.strftime('%Y-%m-%d'),
                                        '申购金额': e_amount,
                                        '买入净值': e_buy_nav,
                                        '确认份额': e_shares,
                                        '确认费用': e_fee,
                                        '最新净值': e_latest_nav if e_latest_nav > 0 else None,
                                        '是否赎回': e_is_redeemed,
                                        '赎回净值': e_red_nav if (e_is_redeemed and e_red_nav > 0) else None,
                                        '赎回日期': e_red_date.strftime('%Y-%m-%d') if e_red_date else "",
                                        '赎回份额': e_red_shares,
                                        '赎回金额': e_red_amount
                                    }
                                    st.session_state["sip_records"].iloc[selected_idx] = updated_row
                                    st.success("记录更新成功！")
                                    st.rerun()
                    elif len(selected_indices) > 1:
                        st.info("💡 当前勾选了多条记录，可点击上方的按钮进行【批量删除】。如需编辑详情，请单独勾选单条记录。")
                else:
                    st.info("💡 请勾选表格首列【选择】中的复选框，即可直接对此笔或多笔记录进行修改/删除。")

                # --- 报告导出工具 ---
                st.write("---")
                st.markdown("### 📄 导出持仓报告")
                docx_data = generate_docx_report(df_result)

                c1, c2 = st.columns([1, 2])
                with c1:
                    st.download_button(
                        label="📝 导出Word格式报告 (.docx)",
                        data=docx_data,
                        file_name=f"基金定投持仓分析报告_{datetime.now().strftime('%Y%m%d')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
            except Exception as e:
                st.error(f"处理数据时发生错误: {str(e)}")
        else:
            st.info("👈 请在左侧侧边栏【上传数据文件】或通过【✍️ 手工新增定投笔数】录入数据。")
            st.markdown("#### 💡 系统解析字段定义")
            st.markdown("""
            - **基金代码**: 6位标准基金代码（例如 `000001`）
            - **最新净值**: 未赎回时计算收益参考值。可手动输入；若留空/填0则自动通过 **AKShare** 获取
            - **赎回净值**: 已赎回时计算收益参考值。可手动输入或根据赎回金额反推
            - **年化收益率算法**: 采用持有期实际复利公式 $(1 + R_{cum})^{365 / Days} - 1$ 计算
            """)

    # 选项卡 2: 保存设置与记录导出
    with tab_storage:
        st.markdown("### ⚙️ 本地 JSON 储存配置")
        st.info("设置本地 JSON 文件的保存路径。下次启动程序时，系统会自动读取该路径下的记录，无需重复录入。")

        path_input = st.text_input(
            "自定义 JSON 保存路径",
            value=st.session_state["custom_save_path"],
            help="输入相对路径或绝对路径，如 ./data/my_records.json"
        )
        st.session_state["custom_save_path"] = path_input

        col_save, col_load = st.columns(2)
        with col_save:
            if st.button("💾 保存当前记录到本地 JSON", use_container_width=True):
                if not st.session_state["sip_records"].empty:
                    success, msg = save_records_to_json(st.session_state["sip_records"],
                                                        st.session_state["custom_save_path"])
                    if success:
                        st.success(msg)
                    else:
                        st.error(msg)
                else:
                    st.warning("当前没有可保存的交易记录。")

        with col_load:
            if st.button("🔄 从本地 JSON 重新加载记录", use_container_width=True):
                loaded_df = load_records_from_json(st.session_state["custom_save_path"])
                if not loaded_df.empty:
                    st.session_state["sip_records"] = loaded_df
                    st.success(f"成功读取本地 JSON 数据，共 {len(loaded_df)} 条记录！")
                    st.rerun()
                else:
                    st.warning("未能在指定路径找到有效的 JSON 文件，或文件内容为空。")

        st.write("---")

        st.markdown("### 📤 导出数据记录（便于下次手工上传）")
        st.caption(
            "可以将当前已上传/录入的所有数据导出为 Excel 或 CSV 文件，以便下次直接使用侧边栏【上传数据文件】快速恢复。")

        if not st.session_state["sip_records"].empty:
            exp_col1, exp_col2 = st.columns(2)

            with exp_col1:
                raw_excel_bytes = export_raw_records_to_excel(st.session_state["sip_records"])
                st.download_button(
                    label="📊 导出为 Excel 文件 (.xlsx)",
                    data=raw_excel_bytes,
                    file_name=f"定投记录数据_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

            with exp_col2:
                raw_csv_bytes = export_raw_records_to_csv(st.session_state["sip_records"])
                st.download_button(
                    label="📄 导出为 CSV 文件 (.csv)",
                    data=raw_csv_bytes,
                    file_name=f"定投记录数据_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                    mime="text/csv",
                    use_container_width=True
                )
        else:
            st.caption("暂无数据记录可供导出。")


if __name__ == '__main__':
    main()
