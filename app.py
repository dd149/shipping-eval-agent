import streamlit as st
import pandas as pd
from datetime import datetime, timedelta
from io import BytesIO
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import plotly.express as px
import os
from pathlib import Path

st.set_page_config(
    page_title="国际航运管理专业教育教学审核评估智能体",
    page_icon="⚓",
    layout="wide"
)

DATA_FILE = "agent_data.xlsx"

MATERIAL_DIR = "materials"

Path(MATERIAL_DIR).mkdir(exist_ok=True)

# =========================
# 登录用户与角色权限配置
# =========================
USERS = {
    "expert": {
        "password": "123456",
        "name": "评估专家",
        "role": "评估专家"
    },
    "team": {
        "password": "123456",
        "name": "迎评工作组",
        "role": "迎评工作组"
    },
    "monitor": {
        "password": "123456",
        "name": "教学质量监测人员",
        "role": "教学质量监测人员"
    },
    "admin": {
        "password": "admin123",
        "name": "系统管理员",
        "role": "系统管理员"
    }
}

ROLE_PAGES = {
    "评估专家": [
        "首页总览",
        "指标诊断",
        "证据链查询",
        "智能问答",
        "专家问答材料",
        "自动报告"
    ],
    "迎评工作组": [
        "首页总览",
        "指标诊断",
        "证据链查询",
        "整改任务",
        "智能问答",
        "专家问答材料",
        "自动报告",
        "数据表管理",
	"材料上传与证据维护"
    ],
    "教学质量监测人员": [
        "首页总览",
        "指标诊断",
        "整改任务",
        "自动报告"
    ],
    "系统管理员": [
        "首页总览",
        "指标诊断",
        "证据链查询",
        "整改任务",
        "智能问答",
        "专家问答材料",
        "自动报告",
        "数据表管理",
	"材料上传与证据维护"
    ]
}

ROLE_DESCRIPTION = {
    "评估专家": "主要用于查看专业建设状态、指标诊断结果、证据链与自动报告。",
    "迎评工作组": "主要用于查看全部模块，组织材料、跟踪整改任务并生成迎评报告。",
    "教学质量监测人员": "主要用于查看指标状态、风险问题和整改任务，服务日常质量监测。",
    "系统管理员": "拥有全部模块访问权限，用于系统维护、数据查看和权限测试。"
}

# =========================
# 页面美化样式
# =========================
st.markdown(
    """
    <style>
    .main {
        background-color: #F6F8FB;
    }

    .block-container {
        padding-top: 1.8rem;
        padding-bottom: 2rem;
    }

    .dashboard-title {
        font-size: 34px;
        font-weight: 800;
        color: #123047;
        margin-bottom: 4px;
    }

    .dashboard-subtitle {
        font-size: 15px;
        color: #5D6D7E;
        margin-bottom: 24px;
    }

    .kpi-card {
        background: linear-gradient(135deg, #FFFFFF 0%, #F4FAFC 100%);
        border: 1px solid #E4EEF2;
        border-radius: 18px;
        padding: 20px 22px;
        box-shadow: 0 8px 24px rgba(18, 48, 71, 0.08);
        min-height: 118px;
    }

    .kpi-title {
        font-size: 14px;
        color: #607D8B;
        margin-bottom: 10px;
    }

    .kpi-value {
        font-size: 32px;
        font-weight: 800;
        color: #123047;
    }

    .kpi-note {
        font-size: 13px;
        color: #7B8A8B;
        margin-top: 6px;
    }

    .section-card {
        background-color: #FFFFFF;
        border-radius: 18px;
        padding: 22px;
        border: 1px solid #E8EEF2;
        box-shadow: 0 8px 24px rgba(18, 48, 71, 0.06);
        margin-bottom: 18px;
    }

    .risk-normal {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        background-color: #E8F6EF;
        color: #168A52;
        font-weight: 700;
        font-size: 13px;
    }

    .risk-mid {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        background-color: #FFF4E1;
        color: #B26A00;
        font-weight: 700;
        font-size: 13px;
    }

    .risk-high {
        display: inline-block;
        padding: 4px 10px;
        border-radius: 999px;
        background-color: #FDECEA;
        color: #C0392B;
        font-weight: 700;
        font-size: 13px;
    }

    .small-muted {
        font-size: 13px;
        color: #7B8A8B;
    }

    .metric-warning {
        color: #C0392B;
        font-weight: 700;
    }

    div[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #123047 0%, #1E5368 100%);
    }

    div[data-testid="stSidebar"] * {
        color: white !important;
    }

    .stRadio > div {
        gap: 6px;
    }
    </style>
    """,
    unsafe_allow_html=True
)

# =========================
# 1. 数据读取
# =========================
def load_data():
    try:
        indicators = pd.read_excel(DATA_FILE, sheet_name="指标库", engine="openpyxl")
        raw_data = pd.read_excel(DATA_FILE, sheet_name="原始数据表", engine="openpyxl")
        evidence = pd.read_excel(DATA_FILE, sheet_name="证据链表", engine="openpyxl")

        try:
            knowledge_base = pd.read_excel(DATA_FILE, sheet_name="知识库", engine="openpyxl")
        except Exception:
            knowledge_base = pd.DataFrame(columns=["knowledge_id", "知识类别", "知识标题", "知识内容"])

        return indicators, raw_data, evidence, knowledge_base

    except Exception as e:
        st.error(f"读取 agent_data.xlsx 失败：{e}")
        st.stop()

def save_agent_data(indicators, raw_data, evidence, knowledge_base):
    """
    将当前数据保存回 agent_data.xlsx。
    """
    with pd.ExcelWriter(DATA_FILE, engine="openpyxl") as writer:
        indicators.to_excel(writer, sheet_name="指标库", index=False)
        raw_data.to_excel(writer, sheet_name="原始数据表", index=False)
        evidence.to_excel(writer, sheet_name="证据链表", index=False)
        knowledge_base.to_excel(writer, sheet_name="知识库", index=False)


def generate_next_evidence_id(evidence):
    """
    自动生成下一个证据编号。
    例如 E001, E002, E003 ...
    """
    if evidence.empty or "evidence_id" not in evidence.columns:
        return "E001"

    nums = []

    for x in evidence["evidence_id"].dropna().astype(str):
        if x.startswith("E"):
            try:
                nums.append(int(x.replace("E", "")))
            except ValueError:
                pass

    if len(nums) == 0:
        return "E001"

    return f"E{max(nums) + 1:03d}"


def safe_filename(filename):
    """
    简单清理文件名，避免特殊字符影响保存。
    """
    keep_chars = "-_.()[] "
    cleaned = "".join(c for c in filename if c.isalnum() or c in keep_chars or "\u4e00" <= c <= "\u9fff")
    return cleaned.strip() if cleaned.strip() else "uploaded_file"


def delete_uploaded_material(evidence, evidence_id):
    """
    删除上传材料：
    1. 删除 materials 文件夹中的文件
    2. 删除 evidence 表中的对应证据记录
    """
    evidence_new = evidence.copy()

    target_rows = evidence_new[evidence_new["evidence_id"].astype(str) == str(evidence_id)]

    if target_rows.empty:
        return evidence_new, False, "未找到对应证据记录。"

    file_deleted = False
    file_message = ""

    # 删除本地材料文件
    if "文件路径" in evidence_new.columns:
        file_path = target_rows.iloc[0].get("文件路径", "")

        if isinstance(file_path, str) and file_path.strip() != "":
            if os.path.exists(file_path):
                try:
                    os.remove(file_path)
                    file_deleted = True
                    file_message = f"已删除材料文件：{file_path}"
                except Exception as e:
                    file_message = f"证据记录将删除，但材料文件删除失败：{e}"
            else:
                file_message = "材料文件路径存在，但本地文件已不存在。"

    # 删除证据链记录
    evidence_new = evidence_new[evidence_new["evidence_id"].astype(str) != str(evidence_id)].copy()

    if file_message == "":
        file_message = "该证据记录未关联本地材料文件，仅删除证据链记录。"

    return evidence_new, True, file_message


def get_uploaded_material_records(evidence):
    """
    获取通过系统上传的材料记录。
    """
    if evidence.empty or "文件路径" not in evidence.columns:
        return pd.DataFrame()

    records = evidence[
        evidence["文件路径"].notna()
        & (evidence["文件路径"].astype(str).str.strip() != "")
    ].copy()

    return records

def calculate_current_values(indicators, raw_data, evidence):
    result = indicators.copy()

    result["当前值"] = result["当前值"].astype(float)
    result["目标值"] = result["目标值"].astype(float)
    result["风险阈值"] = result["风险阈值"].astype(float)
    result["权重"] = result["权重"].astype(float)

    raw_data = raw_data.copy()
    raw_data["分子值"] = pd.to_numeric(raw_data["分子值"], errors="coerce")
    raw_data["分母值"] = pd.to_numeric(raw_data["分母值"], errors="coerce")

    for _, row in raw_data.iterrows():
        indicator_id = row["indicator_id"]
        formula_type = row["计算方式"]

        if formula_type == "比例":
            numerator = row["分子值"]
            denominator = row["分母值"]

            if pd.isna(numerator) or pd.isna(denominator) or denominator == 0:
                calculated_value = 0.0
            else:
                calculated_value = round(numerator / denominator * 100, 2)

            result.loc[result["indicator_id"] == indicator_id, "当前值"] = float(calculated_value)

    evidence_count = len(evidence)
    verified_count = len(evidence[evidence["核验状态"] == "已核验"])

    if evidence_count > 0:
        trace_rate = round(verified_count / evidence_count * 100, 2)
    else:
        trace_rate = 0.0

    result.loc[result["indicator_id"] == "I008", "当前值"] = float(trace_rate)

    return result

def init_auth_state():
    """
    初始化登录状态。
    """
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False

    if "username" not in st.session_state:
        st.session_state.username = ""

    if "user_name" not in st.session_state:
        st.session_state.user_name = ""

    if "role" not in st.session_state:
        st.session_state.role = ""


def logout():
    """
    退出登录。
    """
    st.session_state.authenticated = False
    st.session_state.username = ""
    st.session_state.user_name = ""
    st.session_state.role = ""
    st.rerun()


def render_login_page():
    """
    登录页面。
    """
    st.markdown(
        """
        <div style="
            max-width: 760px;
            margin: 40px auto 20px auto;
            background: linear-gradient(135deg, #123047 0%, #1E5368 100%);
            padding: 38px 42px;
            border-radius: 24px;
            box-shadow: 0 12px 36px rgba(18,48,71,0.18);
            color: white;
        ">
            <div style="font-size: 34px; font-weight: 900; margin-bottom: 8px;">
                ⚓ 国际航运管理专业教育教学审核评估智能体
            </div>
            <div style="font-size: 15px; opacity: 0.88;">
                面向评估专家、迎评工作组与教学质量监测人员的专业评估辅助平台
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    col_left, col_mid, col_right = st.columns([1, 1.15, 1])

    with col_mid:
        st.markdown("### 用户登录")

        with st.form("login_form"):
            username = st.text_input("账号")
            password = st.text_input("密码", type="password")
            submitted = st.form_submit_button("登录系统", use_container_width=True)

            if submitted:
                if username in USERS and USERS[username]["password"] == password:
                    st.session_state.authenticated = True
                    st.session_state.username = username
                    st.session_state.user_name = USERS[username]["name"]
                    st.session_state.role = USERS[username]["role"]
                    st.rerun()
                else:
                    st.error("账号或密码错误，请重新输入。")

        st.info(
            "演示账号：expert / 123456；team / 123456；monitor / 123456；admin / admin123"
        )


def require_login():
    """
    登录校验。未登录时显示登录页，并停止后续页面渲染。
    """
    init_auth_state()

    if not st.session_state.authenticated:
        render_login_page()
        st.stop()

def render_kpi_card(title, value, note=""):
    """
    渲染首页 KPI 卡片。
    """
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-title">{title}</div>
            <div class="kpi-value">{value}</div>
            <div class="kpi-note">{note}</div>
        </div>
        """,
        unsafe_allow_html=True
    )


def render_risk_badge(risk_level):
    """
    渲染风险等级标签。
    """
    if risk_level == "高风险":
        return '<span class="risk-high">高风险</span>'
    elif risk_level == "中风险":
        return '<span class="risk-mid">中风险</span>'
    else:
        return '<span class="risk-normal">正常</span>'


def get_risk_color(risk_level):
    """
    给图表使用的风险颜色。
    """
    color_map = {
        "正常": "#2EAD68",
        "中风险": "#F0A202",
        "高风险": "#D64545"
    }
    return color_map.get(risk_level, "#607D8B")


def make_indicator_display_df(indicators_updated):
    """
    为页面展示准备指标表。
    """
    df = indicators_updated.copy()
    df["风险标签"] = df["风险等级"].apply(render_risk_badge)
    return df

def get_risk_level(row):
    current = row["当前值"]
    threshold = row["风险阈值"]
    target = row["目标值"]

    if current < threshold:
        return "高风险"
    elif current < target:
        return "中风险"
    else:
        return "正常"


def generate_task_suggestion(indicator_id, indicator_name):
    suggestions = {
        "I001": "进一步对照国际航运管理行业需求，修订培养目标表述，补充行业专家论证材料。",
        "I002": "优化航运特色课程结构，增加绿色航运、智慧港口、航运供应链等方向课程支撑材料。",
        "I003": "提高航运仿真实验室在课程教学中的嵌入比例，补充实验预约、使用记录和实验报告样本。",
        "I004": "补齐课程大纲、教学日历、课件、案例库、作业与考核材料，形成标准化课程资源包。",
        "I005": "鼓励教师参加港航企业实践、行业培训和双师型能力认证，补充教师实践经历证明材料。",
        "I006": "加强学生竞赛、实习、创新项目和行业证书成果归档，形成学生发展成果清单。",
        "I007": "建立教学反馈、问题整改、结果复核的闭环台账，明确整改责任人和完成时间。",
        "I008": "补充未核验证据材料，统一证据编号、来源系统、责任部门和核验状态，提高数据可追溯性。"
    }

    return suggestions.get(indicator_id, f"围绕“{indicator_name}”补充数据材料，完善整改措施和证据链。")


def generate_rectification_tasks(indicators_updated):
    risk_items = indicators_updated[indicators_updated["风险等级"] != "正常"].copy()
    tasks = []
    today = datetime.today()

    for _, row in risk_items.iterrows():
        risk_level = row["风险等级"]

        if risk_level == "高风险":
            priority = "高"
            due_days = 30
        else:
            priority = "中"
            due_days = 60

        task = [
            f"T{len(tasks)+1:03d}",
            row["indicator_id"],
            row["一级维度"],
            row["二级指标"],
            row["风险等级"],
            row["当前值"],
            row["目标值"],
            row["单位"],
            row["责任部门"],
            priority,
            (today + timedelta(days=due_days)).strftime("%Y-%m-%d"),
            generate_task_suggestion(row["indicator_id"], row["二级指标"]),
            "待整改"
        ]

        tasks.append(task)

    tasks_df = pd.DataFrame(tasks, columns=[
        "task_id", "indicator_id", "一级维度", "问题指标", "风险等级", "当前值", "目标值", "单位",
        "责任部门", "优先级", "截止日期", "整改建议", "任务状态"
    ])

    return tasks_df


def generate_full_report(indicators_updated, evidence, tasks):
    total_score = indicators_updated["加权得分"].sum()
    evidence_count = len(evidence)
    verified_count = len(evidence[evidence["核验状态"] == "已核验"])

    if evidence_count > 0:
        trace_rate = round(verified_count / evidence_count * 100, 2)
    else:
        trace_rate = 0

    high_risk = indicators_updated[indicators_updated["风险等级"] == "高风险"]
    mid_risk = indicators_updated[indicators_updated["风险等级"] == "中风险"]
    normal = indicators_updated[indicators_updated["风险等级"] == "正常"]

    report = f"""
# 国际航运管理专业教育教学审核评估智能体诊断报告

## 一、总体评价

本次系统共纳入 {len(indicators_updated)} 个评估指标，覆盖培养目标、课程体系、实践教学、教学资源、师资队伍、学生发展、质量保障和数据治理等方面。

系统根据原始数据和证据链自动计算各项指标，得到综合评估得分为 **{total_score:.2f} 分**。

从风险结构看，当前共有：

- 正常指标：{len(normal)} 项
- 中风险指标：{len(mid_risk)} 项
- 高风险指标：{len(high_risk)} 项

整体来看，国际航运管理专业已经具备一定的专业建设基础，但在实践教学支撑、师资实践能力、质量反馈闭环和证据链完整性方面仍需进一步加强。

## 二、指标风险诊断
"""

    for _, row in indicators_updated.iterrows():
        report += f"""
### {row['indicator_id']} {row['一级维度']}：{row['二级指标']}

该指标当前值为 **{row['当前值']}{row['单位']}**，目标值为 **{row['目标值']}{row['单位']}**，风险阈值为 **{row['风险阈值']}{row['单位']}**。

系统判断风险等级为：**{row['风险等级']}**。

责任部门：{row['责任部门']}。
"""

    report += f"""

## 三、证据链核验情况

系统当前共关联证据材料 **{evidence_count}** 条，其中已核验证据 **{verified_count}** 条，证据核验率为 **{trace_rate}%**。

证据链建设的重点不只是“有材料”，更重要的是能够说明材料来源、责任部门、生成时间、核验状态和对应指标。

## 四、整改任务清单
"""

    if len(tasks) == 0:
        report += "当前暂无需要整改的风险指标。\n"
    else:
        for _, row in tasks.iterrows():
            report += f"""
### {row['task_id']} {row['问题指标']}

- 风险等级：{row['风险等级']}
- 当前值：{row['当前值']}{row['单位']}
- 目标值：{row['目标值']}{row['单位']}
- 责任部门：{row['责任部门']}
- 优先级：{row['优先级']}
- 截止日期：{row['截止日期']}
- 整改建议：{row['整改建议']}
- 当前状态：{row['任务状态']}
"""

    report += """

## 五、专业建设建议

建议后续围绕“指标体系—数据采集—证据链核验—风险诊断—整改闭环—报告生成”六个环节持续完善系统建设。

对于国际航运管理专业而言，应重点突出航运经济、港口物流、国际航运法规、智慧港口、绿色航运、航运供应链等专业特色，将专业课程、实验平台、行业实践和学生发展成果统一纳入评估证据链。

同时，应建立常态化数据更新机制，使审核评估工作从阶段性材料整理转向日常化质量监测。
"""

    return report
def set_doc_font(doc):
    """
    设置 Word 文档默认中文字体。
    """
    styles = doc.styles

    for style_name in ["Normal", "Title", "Heading 1", "Heading 2", "Heading 3"]:
        if style_name in styles:
            style = styles[style_name]
            style.font.name = "宋体"
            style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
            style.font.size = Pt(11)


def add_table_from_dataframe(doc, df, title=None):
    """
    将 DataFrame 写入 Word 表格。
    """
    if title:
        doc.add_heading(title, level=2)

    if df.empty:
        doc.add_paragraph("暂无数据。")
        return

    table = doc.add_table(rows=1, cols=len(df.columns))
    table.style = "Table Grid"

    hdr_cells = table.rows[0].cells
    for i, col in enumerate(df.columns):
        hdr_cells[i].text = str(col)

    for _, row in df.iterrows():
        row_cells = table.add_row().cells
        for i, col in enumerate(df.columns):
            row_cells[i].text = str(row[col])


def generate_word_report_bytes(indicators_updated, raw_data, evidence, tasks):
    """
    生成 Word 版诊断报告。
    """
    doc = Document()
    set_doc_font(doc)

    title = doc.add_heading("国际航运管理专业教育教学审核评估智能体诊断报告", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    total_score = indicators_updated["加权得分"].sum()
    evidence_count = len(evidence)
    verified_count = len(evidence[evidence["核验状态"] == "已核验"])
    trace_rate = round(verified_count / evidence_count * 100, 2) if evidence_count > 0 else 0

    high_risk = indicators_updated[indicators_updated["风险等级"] == "高风险"]
    mid_risk = indicators_updated[indicators_updated["风险等级"] == "中风险"]
    normal = indicators_updated[indicators_updated["风险等级"] == "正常"]

    doc.add_heading("一、总体评价", level=1)
    doc.add_paragraph(
        f"本次系统共纳入 {len(indicators_updated)} 个评估指标，覆盖培养目标、课程体系、实践教学、"
        f"教学资源、师资队伍、学生发展、质量保障和数据治理等方面。系统根据原始数据和证据链自动计算各项指标，"
        f"综合评估得分为 {total_score:.2f} 分。"
    )

    doc.add_paragraph(
        f"从风险结构看，当前正常指标 {len(normal)} 项，中风险指标 {len(mid_risk)} 项，"
        f"高风险指标 {len(high_risk)} 项。整体来看，专业已经具备一定建设基础，"
        f"但在实践教学支撑、师资实践能力、质量反馈闭环和证据链完整性方面仍需进一步加强。"
    )

    doc.add_heading("二、核心数据概览", level=1)

    summary_df = pd.DataFrame([
        ["综合评估得分", f"{total_score:.2f}"],
        ["指标数量", len(indicators_updated)],
        ["证据链数量", evidence_count],
        ["已核验证据数量", verified_count],
        ["证据核验率", f"{trace_rate}%"],
        ["高风险指标数量", len(high_risk)],
        ["中风险指标数量", len(mid_risk)],
        ["正常指标数量", len(normal)]
    ], columns=["项目", "数值"])

    add_table_from_dataframe(doc, summary_df, "核心指标汇总")

    doc.add_heading("三、指标风险诊断", level=1)

    indicator_show = indicators_updated[
        ["indicator_id", "一级维度", "二级指标", "当前值", "目标值", "单位", "风险阈值", "风险等级", "责任部门"]
    ]

    add_table_from_dataframe(doc, indicator_show, "指标诊断明细表")

    doc.add_heading("四、高风险问题分析", level=1)

    if high_risk.empty:
        doc.add_paragraph("当前暂无高风险指标。")
    else:
        for _, row in high_risk.iterrows():
            doc.add_heading(f"{row['一级维度']}：{row['二级指标']}", level=2)
            doc.add_paragraph(
                f"该指标当前值为 {row['当前值']}{row['单位']}，目标值为 {row['目标值']}{row['单位']}，"
                f"风险阈值为 {row['风险阈值']}{row['单位']}，系统判断为高风险。"
            )
            doc.add_paragraph(f"责任部门：{row['责任部门']}。")
            doc.add_paragraph(
                "建议围绕该指标补充过程性数据、完善支撑材料、明确整改责任，并在后续评估中持续跟踪。"
            )

    doc.add_heading("五、证据链核验情况", level=1)
    doc.add_paragraph(
        f"系统当前共关联证据材料 {evidence_count} 条，其中已核验证据 {verified_count} 条，"
        f"证据核验率为 {trace_rate}%。证据链建设的重点不只是材料数量，更重要的是明确数据来源、"
        f"责任部门、核验状态和对应指标。"
    )

    evidence_show = evidence[
        ["evidence_id", "indicator_id", "证据名称", "来源系统", "材料类型", "核验状态", "责任部门"]
    ]

    add_table_from_dataframe(doc, evidence_show, "证据链明细表")

    doc.add_heading("六、整改任务清单", level=1)

    if tasks.empty:
        doc.add_paragraph("当前暂无整改任务。")
    else:
        task_show = tasks[
            ["task_id", "一级维度", "问题指标", "风险等级", "当前值", "目标值", "单位", "责任部门", "优先级", "截止日期", "整改建议", "任务状态"]
        ]
        add_table_from_dataframe(doc, task_show, "整改任务表")

    doc.add_heading("七、专业建设建议", level=1)
    doc.add_paragraph(
        "建议后续围绕“指标体系—数据采集—证据链核验—风险诊断—整改闭环—报告生成”六个环节持续完善系统建设。"
        "对于国际航运管理专业而言，应重点突出航运经济、港口物流、国际航运法规、智慧港口、绿色航运、"
        "航运供应链等专业特色，将专业课程、实验平台、行业实践和学生发展成果统一纳入评估证据链。"
    )

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output

def generate_expert_qa(indicators_updated, evidence, tasks):
    """
    根据系统诊断结果自动生成专家可能提问与参考回答。
    """
    total_score = indicators_updated["加权得分"].sum()
    high_risk = indicators_updated[indicators_updated["风险等级"] == "高风险"]
    mid_risk = indicators_updated[indicators_updated["风险等级"] == "中风险"]

    qa_list = []

    qa_list.append({
        "问题": "1. 这个智能体主要解决教育教学审核评估中的什么问题？",
        "参考回答": (
            "本智能体主要解决专业审核评估中材料分散、指标难以量化、证据链不清晰、整改任务难闭环的问题。"
            "系统通过指标库、原始数据表、证据链表和知识库，对国际航运管理专业的培养目标、课程体系、实践教学、"
            "教学资源、师资队伍、学生发展、质量保障和数据治理进行自动诊断，并生成报告和整改建议。"
        )
    })

    qa_list.append({
        "问题": "2. 为什么说这个系统不是普通展示网页，而是评估智能体？",
        "参考回答": (
            "普通展示网页主要呈现固定文字和页面，而本系统能够读取原始数据，自动计算指标当前值，判断风险等级，"
            "关联证据材料，生成整改任务，并基于知识库回答评估问题。因此它具有数据感知、规则判断、证据追溯、"
            "任务生成和报告输出能力，更接近教育教学审核评估智能体。"
        )
    })

    qa_list.append({
        "问题": "3. 当前专业整体评估状态如何？",
        "参考回答": (
            f"根据系统计算，本次共纳入 {len(indicators_updated)} 个指标，综合评估得分为 {total_score:.2f} 分。"
            f"其中高风险指标 {len(high_risk)} 项，中风险指标 {len(mid_risk)} 项。"
            "整体来看，专业建设具有一定基础，但仍需重点关注实践教学支撑、师资实践能力、质量反馈闭环和证据链完整性。"
        )
    })

    qa_list.append({
        "问题": "4. 国际航运管理专业的专业特色体现在哪里？",
        "参考回答": (
            "专业特色主要体现在航运经济、港口物流、国际航运法规、国际贸易、智慧港口、绿色航运、航运供应链和跨境物流等方向。"
            "系统在指标库和知识库中将这些内容纳入课程体系、实践教学和学生发展等维度，用于说明专业建设与行业需求之间的对应关系。"
        )
    })

    qa_list.append({
        "问题": "5. 实践教学支撑不足主要体现在哪里？",
        "参考回答": (
            "从系统诊断看，实践教学支撑主要通过航运仿真实验室利用率体现。若实验室实际使用小时低于可开放小时，"
            "说明实验室资源与课程教学融合不足。系统会进一步关联实验室预约日志、设备使用记录和学生实验报告等证据材料，"
            "用于支撑该判断。"
        )
    })

    qa_list.append({
        "问题": "6. 航运仿真实验室利用率为什么会被判定为风险指标？",
        "参考回答": (
            "系统按照“实际使用小时 / 可开放小时 × 100%”计算实验室利用率，并与目标值和风险阈值进行比较。"
            "如果当前值低于风险阈值，则判定为高风险；如果低于目标值但高于风险阈值，则判定为中风险。"
            "该判断不是人工主观判断，而是由原始数据和阈值规则自动生成。"
        )
    })

    qa_list.append({
        "问题": "7. 证据链在这个系统中有什么作用？",
        "参考回答": (
            "证据链用于说明每个指标的数据和结论从哪里来，是否有可核查材料支撑。系统为每条证据记录证据编号、关联指标、"
            "证据名称、来源系统、材料类型、核验状态和责任部门。这样专家可以从指标结果追溯到原始材料，提升评估材料的可信度。"
        )
    })

    qa_list.append({
        "问题": "8. 系统如何形成整改闭环？",
        "参考回答": (
            "系统会根据风险等级自动生成整改任务，包括问题指标、风险等级、责任部门、优先级、截止日期、整改建议和任务状态。"
            "这使评估工作从发现问题进一步延伸到责任分配、材料补充、过程整改和结果复核，形成持续改进闭环。"
        )
    })

    qa_list.append({
        "问题": "9. 这个系统后续如何接入真实学校数据？",
        "参考回答": (
            "当前原型使用 Excel 作为数据源，后续可以逐步接入教务系统、学习平台、实验室管理平台、人事系统、学生管理系统和质量监测平台。"
            "接入后，系统可以从真实业务系统中自动获取课程、教师、实验室、学生发展和质量反馈数据，实现常态化质量监测。"
        )
    })

    qa_list.append({
        "问题": "10. 这个系统还有哪些可以继续优化的方向？",
        "参考回答": (
            "后续可以从四个方面继续优化：第一，扩展指标库，使指标更符合学校审核评估体系；第二，接入真实业务系统数据；"
            "第三，引入大模型，实现更自然的政策问答和材料问答；第四，增加权限管理和操作留痕，使系统能够支持正式迎评工作。"
        )
    })

    # 根据高风险指标动态追加问题
    for _, row in high_risk.iterrows():
        qa_list.append({
            "问题": f"动态问题：为什么“{row['二级指标']}”被判定为高风险？",
            "参考回答": (
                f"系统显示，“{row['二级指标']}”当前值为 {row['当前值']}{row['单位']}，"
                f"目标值为 {row['目标值']}{row['单位']}，风险阈值为 {row['风险阈值']}{row['单位']}。"
                f"由于当前值低于风险阈值，因此被判定为高风险。建议由{row['责任部门']}牵头整改，"
                "补充相关过程数据和支撑证据。"
            )
        })

    return pd.DataFrame(qa_list)


def generate_expert_qa_word_bytes(qa_df):
    """
    生成专家问答 Word 文档。
    """
    doc = Document()
    set_doc_font(doc)

    title = doc.add_heading("国际航运管理专业教育教学审核评估智能体专家问答材料", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(
        "本材料由系统根据指标诊断结果、证据链、整改任务和知识库自动生成，"
        "用于辅助迎评工作组准备专家访谈、现场提问和答辩说明。"
    )

    for _, row in qa_df.iterrows():
        doc.add_heading(row["问题"], level=1)
        doc.add_paragraph(row["参考回答"])

    output = BytesIO()
    doc.save(output)
    output.seek(0)
    return output

def build_dynamic_knowledge(indicators_updated, raw_data, evidence, tasks, knowledge_base):
    """
    将指标库、原始数据、证据链、整改任务和人工知识库统一整理为可检索知识库。
    """
    docs = []

    # 1. 人工知识库
    for _, row in knowledge_base.iterrows():
        docs.append({
            "来源类型": "人工知识库",
            "标题": str(row.get("知识标题", "")),
            "内容": str(row.get("知识内容", "")),
            "关联编号": str(row.get("knowledge_id", ""))
        })

    # 2. 指标诊断知识
    for _, row in indicators_updated.iterrows():
        content = (
            f"{row['一级维度']}中的{row['二级指标']}，指标说明为：{row['指标说明']}。"
            f"当前值为{row['当前值']}{row['单位']}，目标值为{row['目标值']}{row['单位']}，"
            f"风险阈值为{row['风险阈值']}{row['单位']}，风险等级为{row['风险等级']}，"
            f"责任部门为{row['责任部门']}。"
        )
        docs.append({
            "来源类型": "指标诊断",
            "标题": f"{row['一级维度']} - {row['二级指标']}",
            "内容": content,
            "关联编号": row["indicator_id"]
        })

    # 3. 原始数据知识
    for _, row in raw_data.iterrows():
        content = (
            f"{row['数据项']}的原始数据来自{row['来源系统']}。"
            f"分子为{row['分子名称']}，数值为{row['分子值']}；"
            f"分母为{row['分母名称']}，数值为{row['分母值']}。"
            f"该数据用于：{row['说明']}。"
        )
        docs.append({
            "来源类型": "原始数据",
            "标题": row["数据项"],
            "内容": content,
            "关联编号": row["data_id"]
        })

    # 4. 证据链知识
    for _, row in evidence.iterrows():
        content = (
            f"证据材料{row['证据名称']}，来源系统为{row['来源系统']}，"
            f"材料类型为{row['材料类型']}，核验状态为{row['核验状态']}，"
            f"责任部门为{row['责任部门']}。说明：{row['说明']}。"
        )
        docs.append({
            "来源类型": "证据链",
            "标题": row["证据名称"],
            "内容": content,
            "关联编号": row["evidence_id"]
        })

    # 5. 整改任务知识
    for _, row in tasks.iterrows():
        content = (
            f"整改任务{row['task_id']}针对{row['问题指标']}。"
            f"风险等级为{row['风险等级']}，当前值为{row['当前值']}{row['单位']}，"
            f"目标值为{row['目标值']}{row['单位']}，责任部门为{row['责任部门']}，"
            f"优先级为{row['优先级']}，截止日期为{row['截止日期']}。"
            f"整改建议为：{row['整改建议']}。"
        )
        docs.append({
            "来源类型": "整改任务",
            "标题": row["问题指标"],
            "内容": content,
            "关联编号": row["task_id"]
        })

    return pd.DataFrame(docs)


def knowledge_qa(question, knowledge_docs, top_k=5):
    """
    基于 TF-IDF 相似度的本地知识库问答。
    不调用外部大模型，适合本地演示。
    """
    if knowledge_docs.empty:
        return "当前知识库为空，请先维护知识库内容。", pd.DataFrame()

    texts = (knowledge_docs["标题"].astype(str) + "。" + knowledge_docs["内容"].astype(str)).tolist()

    vectorizer = TfidfVectorizer(
        analyzer="char",
        ngram_range=(2, 4)
    )

    tfidf_matrix = vectorizer.fit_transform(texts)
    question_vector = vectorizer.transform([question])

    similarities = cosine_similarity(question_vector, tfidf_matrix).flatten()

    knowledge_docs = knowledge_docs.copy()
    knowledge_docs["相关度"] = similarities

    top_docs = knowledge_docs.sort_values("相关度", ascending=False).head(top_k)

    if top_docs["相关度"].max() <= 0:
        return "当前知识库中没有检索到与该问题明显相关的内容。你可以换一种问法，或补充知识库材料。", top_docs

    answer = "根据知识库检索结果，可以得到如下回答：\n\n"

    for idx, row in top_docs.iterrows():
        if row["相关度"] > 0:
            answer += (
                f"【{row['来源类型']}｜{row['标题']}】\n"
                f"{row['内容']}\n\n"
            )

    answer += "综合来看，该问题应结合指标当前值、风险等级、证据链核验状态和整改任务进行判断。"

    return answer, top_docs

def to_excel_bytes(indicators_updated, raw_data, evidence, tasks):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        indicators_updated.to_excel(writer, sheet_name="指标诊断结果", index=False)
        raw_data.to_excel(writer, sheet_name="原始数据表", index=False)
        evidence.to_excel(writer, sheet_name="证据链表", index=False)
        tasks.to_excel(writer, sheet_name="整改任务表", index=False)
    output.seek(0)
    return output


# =========================
# 2. 主数据计算
# =========================
require_login()

try:
    indicators, raw_data, evidence, knowledge_base = load_data()
except FileNotFoundError:
    st.error("未找到 agent_data.xlsx。请确认 app.py 和 agent_data.xlsx 在同一个文件夹。")
    st.stop()
indicators_updated = calculate_current_values(indicators, raw_data, evidence)
indicators_updated["风险等级"] = indicators_updated.apply(get_risk_level, axis=1)
indicators_updated["加权得分"] = indicators_updated["当前值"] * indicators_updated["权重"]

tasks = generate_rectification_tasks(indicators_updated)

knowledge_docs = build_dynamic_knowledge(indicators_updated, raw_data, evidence, tasks, knowledge_base)

expert_qa = generate_expert_qa(indicators_updated, evidence, tasks)

total_score = indicators_updated["加权得分"].sum()
evidence_count = len(evidence)
verified_count = len(evidence[evidence["核验状态"] == "已核验"])
trace_rate = round(verified_count / evidence_count * 100, 2) if evidence_count > 0 else 0


# =========================
# 3. 页面导航
# =========================
st.sidebar.title("⚓ 功能导航")

st.sidebar.markdown(
    f"""
    **当前用户：** {st.session_state.user_name}  
    **角色权限：** {st.session_state.role}
    """
)

st.sidebar.caption(ROLE_DESCRIPTION.get(st.session_state.role, ""))

st.sidebar.markdown("---")

available_pages = ROLE_PAGES.get(st.session_state.role, ["首页总览"])

page = st.sidebar.radio(
    "请选择模块",
    available_pages
)

st.sidebar.markdown("---")

if st.sidebar.button("退出登录", use_container_width=True):
    logout()

st.sidebar.caption("国际航运管理专业教育教学审核评估智能体")

# =========================
# 4. 首页总览
# =========================
if page == "首页总览":
    st.markdown(
        """
        <div class="dashboard-title">⚓ 国际航运管理专业教育教学审核评估智能体</div>
        <div class="dashboard-subtitle">
        面向评估专家、迎评工作组与教学质量监测人员的专业评估辅助驾驶舱
        </div>
        """,
        unsafe_allow_html=True
    )

    high_count = len(indicators_updated[indicators_updated["风险等级"] == "高风险"])
    mid_count = len(indicators_updated[indicators_updated["风险等级"] == "中风险"])
    normal_count = len(indicators_updated[indicators_updated["风险等级"] == "正常"])

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        render_kpi_card("综合评估得分", f"{total_score:.2f}", "基于指标权重自动计算")

    with col2:
        render_kpi_card("指标数量", f"{len(indicators_updated)}", "覆盖专业建设核心维度")

    with col3:
        render_kpi_card("证据链数量", f"{evidence_count}", f"已核验 {verified_count} 条")

    with col4:
        render_kpi_card("证据核验率", f"{trace_rate}%", "反映材料可追溯程度")

    st.markdown("<br>", unsafe_allow_html=True)

    left_col, right_col = st.columns([1.2, 1])

    with left_col:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.subheader("一、各维度指标状态")

        chart_df = indicators_updated.copy()
        chart_df["指标名称"] = chart_df["一级维度"] + "：" + chart_df["二级指标"]

        fig_bar = px.bar(
            chart_df,
            x="当前值",
            y="指标名称",
            orientation="h",
            color="风险等级",
            color_discrete_map={
                "正常": "#2EAD68",
                "中风险": "#F0A202",
                "高风险": "#D64545"
            },
            hover_data=["目标值", "风险阈值", "责任部门"],
            title="指标当前值与风险状态"
        )

        fig_bar.update_layout(
            height=470,
            margin=dict(l=10, r=10, t=50, b=10),
            xaxis_title="当前值",
            yaxis_title="",
            legend_title="风险等级"
        )

        st.plotly_chart(fig_bar, use_container_width=True)
        st.markdown('</div>', unsafe_allow_html=True)

    with right_col:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.subheader("二、风险结构")

        risk_df = pd.DataFrame({
            "风险等级": ["正常", "中风险", "高风险"],
            "数量": [normal_count, mid_count, high_count]
        })

        fig_pie = px.pie(
            risk_df,
            names="风险等级",
            values="数量",
            hole=0.55,
            color="风险等级",
            color_discrete_map={
                "正常": "#2EAD68",
                "中风险": "#F0A202",
                "高风险": "#D64545"
            },
            title="风险等级占比"
        )

        fig_pie.update_layout(
            height=360,
            margin=dict(l=10, r=10, t=50, b=10),
            legend_title="风险等级"
        )

        st.plotly_chart(fig_pie, use_container_width=True)

        st.markdown(
            f"""
            <div class="small-muted">
            当前系统识别出 <b>{high_count}</b> 项高风险指标，
            <b>{mid_count}</b> 项中风险指标，
            <b>{normal_count}</b> 项正常指标。
            </div>
            """,
            unsafe_allow_html=True
        )
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("三、重点风险提醒")

    high_risk = indicators_updated[indicators_updated["风险等级"] == "高风险"]

    if high_risk.empty:
        st.success("当前暂无高风险指标，整体运行状态较为稳定。")
    else:
        for _, row in high_risk.iterrows():
            st.error(
                f"【{row['一级维度']} - {row['二级指标']}】当前值为 {row['当前值']}{row['单位']}，"
                f"低于风险阈值 {row['风险阈值']}{row['单位']}。建议由 {row['责任部门']} 优先整改。"
            )

    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("四、系统运行逻辑")

    st.info(
        "本系统以“指标库—原始数据—证据链—风险诊断—整改任务—知识库问答—报告生成”为主线，"
        "将国际航运管理专业教育教学审核评估工作从静态材料展示转化为数据驱动的动态诊断过程。"
    )
    st.markdown('</div>', unsafe_allow_html=True)

    st.success(
        f"当前登录角色：{st.session_state.role}。"
        f"{ROLE_DESCRIPTION.get(st.session_state.role, '')}"
    )
# =========================
# 5. 指标诊断
# =========================
elif page == "指标诊断":
    st.title("指标诊断")

    st.write("本模块用于查看各项指标的当前值、目标值、风险阈值、风险等级和责任部门。")

    col1, col2, col3 = st.columns(3)

    with col1:
        risk_filter = st.selectbox(
            "按风险等级筛选",
            ["全部", "正常", "中风险", "高风险"]
        )

    with col2:
        dimension_filter = st.selectbox(
            "按一级维度筛选",
            ["全部"] + sorted(indicators_updated["一级维度"].unique().tolist())
        )

    with col3:
        dept_filter = st.selectbox(
            "按责任部门筛选",
            ["全部"] + sorted(indicators_updated["责任部门"].unique().tolist())
        )

    show_df = indicators_updated.copy()

    if risk_filter != "全部":
        show_df = show_df[show_df["风险等级"] == risk_filter]

    if dimension_filter != "全部":
        show_df = show_df[show_df["一级维度"] == dimension_filter]

    if dept_filter != "全部":
        show_df = show_df[show_df["责任部门"] == dept_filter]

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("一、指标诊断明细")

    display_df = show_df[
        ["indicator_id", "一级维度", "二级指标", "指标说明", "当前值", "目标值", "单位", "风险阈值", "权重", "加权得分", "风险等级", "责任部门"]
    ].copy()

    st.dataframe(display_df, use_container_width=True)

    st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("二、指标卡片视图")

    if show_df.empty:
        st.warning("当前筛选条件下暂无指标。")
    else:
        for _, row in show_df.iterrows():
            risk_html = render_risk_badge(row["风险等级"])

            st.markdown(
                f"""
                <div style="
                    background-color:#FFFFFF;
                    border:1px solid #E8EEF2;
                    border-radius:16px;
                    padding:18px 20px;
                    margin-bottom:14px;
                    box-shadow:0 6px 18px rgba(18,48,71,0.05);
                ">
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                        <div style="font-size:18px; font-weight:800; color:#123047;">
                            {row['indicator_id']}｜{row['一级维度']}：{row['二级指标']}
                        </div>
                        <div>{risk_html}</div>
                    </div>
                    <div style="font-size:14px; color:#607D8B; margin-top:8px;">
                        {row['指标说明']}
                    </div>
                    <div style="margin-top:12px; font-size:14px; color:#34495E;">
                        当前值：<b>{row['当前值']}{row['单位']}</b>　
                        目标值：<b>{row['目标值']}{row['单位']}</b>　
                        风险阈值：<b>{row['风险阈值']}{row['单位']}</b>　
                        责任部门：<b>{row['责任部门']}</b>
                    </div>
                </div>
                """,
                unsafe_allow_html=True
            )

    st.markdown('</div>', unsafe_allow_html=True)

# =========================
# 6. 证据链查询
# =========================
elif page == "证据链查询":
    st.title("证据链查询")

    selected_indicator = st.selectbox(
        "请选择要查看的指标",
        indicators_updated["indicator_id"] + " - " + indicators_updated["二级指标"]
    )

    selected_id = selected_indicator.split(" - ")[0]

    st.subheader("指标信息")
    st.dataframe(
        indicators_updated[indicators_updated["indicator_id"] == selected_id],
        use_container_width=True
    )

    st.subheader("关联证据")
    related_evidence = evidence[evidence["indicator_id"] == selected_id]

    if len(related_evidence) == 0:
        st.warning("该指标暂未关联证据材料。")
    else:
        st.dataframe(related_evidence, use_container_width=True)


# =========================
# 7. 整改任务
# =========================
elif page == "整改任务":
    st.title("整改任务")

    st.write("本模块根据风险等级自动生成整改任务，明确问题指标、责任部门、优先级、截止日期和整改建议。")

    if tasks.empty:
        st.success("当前暂无整改任务。")
    else:
        high_tasks = tasks[tasks["优先级"] == "高"]
        mid_tasks = tasks[tasks["优先级"] == "中"]

        col1, col2, col3 = st.columns(3)

        with col1:
            render_kpi_card("整改任务总数", len(tasks), "由风险指标自动生成")

        with col2:
            render_kpi_card("高优先级任务", len(high_tasks), "建议优先处理")

        with col3:
            render_kpi_card("中优先级任务", len(mid_tasks), "建议持续跟踪")

        st.markdown("<br>", unsafe_allow_html=True)

        priority_filter = st.selectbox(
            "按优先级筛选",
            ["全部", "高", "中"]
        )

        show_tasks = tasks.copy()

        if priority_filter != "全部":
            show_tasks = show_tasks[show_tasks["优先级"] == priority_filter]

        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.subheader("整改任务表")
        st.dataframe(show_tasks, use_container_width=True)
        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.subheader("整改任务卡片")

        for _, row in show_tasks.iterrows():
            border_color = "#D64545" if row["优先级"] == "高" else "#F0A202"

            st.markdown(
                f"""
                <div style="
                    background-color:#FFFFFF;
                    border-left:6px solid {border_color};
                    border-radius:16px;
                    padding:18px 20px;
                    margin-bottom:14px;
                    box-shadow:0 6px 18px rgba(18,48,71,0.05);
                ">
                    <div style="font-size:18px; font-weight:800; color:#123047;">
                        {row['task_id']}｜{row['一级维度']}：{row['问题指标']}
                    </div>
                    <div style="margin-top:8px; font-size:14px; color:#34495E;">
                        风险等级：<b>{row['风险等级']}</b>　
                        当前值：<b>{row['当前值']}{row['单位']}</b>　
                        目标值：<b>{row['目标值']}{row['单位']}</b>　
                        责任部门：<b>{row['责任部门']}</b>
                    </div>
                    <div style="margin-top:8px; font-size:14px; color:#34495E;">
                        优先级：<b>{row['优先级']}</b>　
                        截止日期：<b>{row['截止日期']}</b>　
                        状态：<b>{row['任务状态']}</b>
                    </div>
                    <div style="margin-top:10px; font-size:14px; color:#607D8B;">
                        整改建议：{row['整改建议']}
                    </div>
                </div>
                """,
                unsafe_allow_html=True
            )

        st.markdown('</div>', unsafe_allow_html=True)

# =========================
# 8. 智能问答
# =========================
elif page == "智能问答":
    st.title("智能问答")

    st.write("当前版本为本地知识库问答版。系统会从指标诊断、原始数据、证据链、整改任务和人工知识库中检索相关内容。")

    question = st.text_input(
        "请输入问题",
        placeholder="例如：实践教学支撑不足体现在哪里？实验室利用率为什么偏低？证据链是否完整？如何准备专家问答？"
    )

    col1, col2 = st.columns([1, 1])

    with col1:
        top_k = st.slider("检索材料数量", min_value=3, max_value=10, value=5)

    with col2:
        show_sources = st.checkbox("显示检索来源", value=True)

    if question:
        answer, top_docs = knowledge_qa(question, knowledge_docs, top_k=top_k)

        st.subheader("系统回答")
        st.markdown(answer)

        if show_sources:
            st.subheader("检索到的相关材料")
            st.dataframe(
                top_docs[["来源类型", "标题", "关联编号", "相关度", "内容"]],
                use_container_width=True
            )

    st.markdown("---")
    st.subheader("可尝试的问题")

    sample_questions = [
        "当前哪些指标存在高风险？",
        "航运仿真实验室利用率为什么偏低？",
        "国际航运管理专业的专业特色体现在哪里？",
        "证据链是否完整？",
        "教学质量反馈闭环存在什么问题？",
        "如何准备专家关于实践教学的提问？",
        "课程体系如何支撑国际航运管理人才培养？"
    ]

    for q in sample_questions:
        st.write(f"- {q}")
# =========================
# 9. 自动报告
# =========================
elif page == "专家问答材料":
    st.title("专家问答材料")

    st.write(
        "本模块根据当前指标诊断结果、证据链和整改任务，自动生成专家可能提问及参考回答，"
        "用于辅助迎评答辩、专家访谈和现场说明。"
    )

    st.subheader("专家可能提问与参考回答")

    for _, row in expert_qa.iterrows():
        with st.expander(row["问题"]):
            st.write(row["参考回答"])

    st.subheader("问答材料表")

    st.dataframe(expert_qa, use_container_width=True)

    qa_word = generate_expert_qa_word_bytes(expert_qa)

    st.download_button(
        label="下载 Word 专家问答材料",
        data=qa_word,
        file_name="国际航运管理专业审核评估智能体_专家问答材料.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

elif page == "材料上传与证据维护":
    st.title("材料上传与证据维护")

    st.write(
        "本模块用于上传评估支撑材料，并将材料绑定到具体指标，形成可追溯证据链。"
        "建议由迎评工作组或系统管理员维护。"
    )

    # =========================
    # 1. 上传新证据材料
    # =========================
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("一、上传新证据材料")

    with st.form("upload_evidence_form"):
        selected_indicator = st.selectbox(
            "选择关联指标",
            indicators_updated["indicator_id"] + " - " + indicators_updated["一级维度"] + " - " + indicators_updated["二级指标"]
        )

        selected_indicator_id = selected_indicator.split(" - ")[0]

        evidence_name = st.text_input(
            "证据名称",
            placeholder="例如：航运仿真实验室2025-2026学年预约日志"
        )

        source_system = st.text_input(
            "来源系统 / 来源部门",
            placeholder="例如：实验室管理平台、教务系统、学习平台、学院办公室"
        )

        material_type = st.selectbox(
            "材料类型",
            ["培养方案", "课程材料", "使用记录", "师资材料", "学生成果", "整改材料", "证据清单", "其他"]
        )

        verify_status = st.selectbox(
            "核验状态",
            ["待核验", "待完善", "已核验"]
        )

        responsible_dept = st.text_input(
            "责任部门",
            placeholder="例如：实验中心、教研室、教学质量办公室"
        )

        description = st.text_area(
            "说明",
            placeholder="说明该材料用于支撑哪个指标、反映什么问题、如何核验。"
        )

        uploaded_file = st.file_uploader(
            "上传材料文件",
            type=["pdf", "doc", "docx", "xls", "xlsx", "csv", "png", "jpg", "jpeg", "txt"]
        )

        submitted = st.form_submit_button("保存证据材料", use_container_width=True)

        if submitted:
            if not evidence_name:
                st.error("请填写证据名称。")
            elif not source_system:
                st.error("请填写来源系统或来源部门。")
            elif not responsible_dept:
                st.error("请填写责任部门。")
            elif uploaded_file is None:
                st.error("请上传材料文件。")
            else:
                new_evidence_id = generate_next_evidence_id(evidence)

                original_name = safe_filename(uploaded_file.name)
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                saved_filename = f"{new_evidence_id}_{timestamp}_{original_name}"
                saved_path = os.path.join(MATERIAL_DIR, saved_filename)

                with open(saved_path, "wb") as f:
                    f.write(uploaded_file.getbuffer())

                new_row = {
                    "evidence_id": new_evidence_id,
                    "indicator_id": selected_indicator_id,
                    "证据名称": evidence_name,
                    "来源系统": source_system,
                    "材料类型": material_type,
                    "核验状态": verify_status,
                    "责任部门": responsible_dept,
                    "说明": description,
                    "文件路径": saved_path,
                    "上传时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                }

                evidence_new = pd.concat(
                    [evidence, pd.DataFrame([new_row])],
                    ignore_index=True
                )

                save_agent_data(indicators, raw_data, evidence_new, knowledge_base)

                try:
                    st.cache_data.clear()
                except Exception:
                    pass

                st.success(f"证据材料已保存，证据编号为：{new_evidence_id}")
                st.info("系统已写入 agent_data.xlsx。页面将刷新。")
                st.rerun()

    st.markdown('</div>', unsafe_allow_html=True)

    # =========================
    # 2. 证据链维护
    # =========================
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("二、证据链状态维护")

    st.write("可以在下表中修改核验状态、责任部门和说明，然后点击保存。")

    editable_cols = [
        "evidence_id",
        "indicator_id",
        "证据名称",
        "来源系统",
        "材料类型",
        "核验状态",
        "责任部门",
        "说明"
    ]

    # 如果旧表里还没有“文件路径”“上传时间”，这里不强制显示，避免报错
    existing_cols = [c for c in editable_cols if c in evidence.columns]

    evidence_edit = st.data_editor(
        evidence[existing_cols],
        use_container_width=True,
        num_rows="fixed",
        column_config={
            "核验状态": st.column_config.SelectboxColumn(
                "核验状态",
                options=["待核验", "待完善", "已核验"]
            )
        }
    )

    if st.button("保存证据链修改", use_container_width=True):
        evidence_saved = evidence.copy()

        for col in existing_cols:
            evidence_saved[col] = evidence_edit[col]

        save_agent_data(indicators, raw_data, evidence_saved, knowledge_base)

        try:
            st.cache_data.clear()
        except Exception:
            pass

        st.success("证据链修改已保存。")
        st.rerun()

    st.markdown('</div>', unsafe_allow_html=True)

    # =========================
    # 3. 已上传材料列表
    # =========================
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("三、已上传材料文件")

    if "文件路径" in evidence.columns:
        file_records = evidence[evidence["文件路径"].notna()]
    else:
        file_records = pd.DataFrame()

    if file_records.empty:
        st.info("当前暂无通过系统上传的材料文件。")
    else:
        for _, row in file_records.iterrows():
            st.markdown(
                f"""
                **{row.get('evidence_id', '')}｜{row.get('证据名称', '')}**  
                关联指标：{row.get('indicator_id', '')}  
                文件路径：`{row.get('文件路径', '')}`  
                上传时间：{row.get('上传时间', '')}
                """
            )

            file_path = row.get("文件路径", "")

            if isinstance(file_path, str) and os.path.exists(file_path):
                with open(file_path, "rb") as f:
                    st.download_button(
                        label=f"下载材料：{os.path.basename(file_path)}",
                        data=f,
                        file_name=os.path.basename(file_path),
                        key=f"download_{row.get('evidence_id', '')}"
                    )

    st.markdown('</div>', unsafe_allow_html=True)
	    # =========================
    # 4. 删除上传材料
    # =========================
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.subheader("四、删除上传材料")

    uploaded_records = get_uploaded_material_records(evidence)

    if uploaded_records.empty:
        st.info("当前暂无可删除的上传材料。")
    else:
        delete_options = (
            uploaded_records["evidence_id"].astype(str)
            + " - "
            + uploaded_records["证据名称"].astype(str)
        ).tolist()

        selected_delete_item = st.selectbox(
            "请选择要删除的上传材料",
            delete_options
        )

        selected_delete_id = selected_delete_item.split(" - ")[0]

        selected_row = uploaded_records[
            uploaded_records["evidence_id"].astype(str) == selected_delete_id
        ].iloc[0]

        st.warning(
            f"你即将删除证据编号：{selected_row['evidence_id']}，"
            f"证据名称：{selected_row['证据名称']}。"
            "删除后，该材料文件和证据链记录都会被移除。"
        )

        st.write("材料文件路径：")
        st.code(str(selected_row.get("文件路径", "")))

        confirm_delete = st.checkbox(
            "我确认删除该上传材料及其证据链记录",
            key="confirm_delete_material"
        )

        if st.button("删除选中材料", use_container_width=True, type="primary"):
            if not confirm_delete:
                st.error("请先勾选确认删除。")
            else:
                evidence_new, success, message = delete_uploaded_material(
                    evidence,
                    selected_delete_id
                )

                if success:
                    save_agent_data(indicators, raw_data, evidence_new, knowledge_base)

                    try:
                        st.cache_data.clear()
                    except Exception:
                        pass

                    st.success("删除成功。")
                    st.info(message)
                    st.rerun()
                else:
                    st.error(message)

    st.markdown('</div>', unsafe_allow_html=True)
	
elif page == "自动报告":
    st.title("自动报告")

    full_report = generate_full_report(indicators_updated, evidence, tasks)

    st.markdown(full_report)

    st.download_button(
        label="下载 Markdown 诊断报告",
        data=full_report,
        file_name="国际航运管理专业审核评估智能体_诊断报告.md",
        mime="text/markdown"
    )

    word_report = generate_word_report_bytes(indicators_updated, raw_data, evidence, tasks)

    st.download_button(
        label="下载 Word 诊断报告",
        data=word_report,
        file_name="国际航运管理专业审核评估智能体_诊断报告.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )

    excel_data = to_excel_bytes(indicators_updated, raw_data, evidence, tasks)

    st.download_button(
        label="下载 Excel 诊断数据包",
        data=excel_data,
        file_name="国际航运管理专业审核评估智能体_诊断数据包.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# =========================
# 10. 数据表管理
# =========================
elif page == "数据表管理":
    st.title("数据表管理")

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "指标库",
        "原始数据表",
        "证据链表",
        "知识库",
        "材料文件"
    ])

    with tab1:
        st.subheader("指标库")
        st.dataframe(indicators, use_container_width=True)

    with tab2:
        st.subheader("原始数据表")
        st.dataframe(raw_data, use_container_width=True)

    with tab3:
        st.subheader("证据链表")
        st.dataframe(evidence, use_container_width=True)

    with tab4:
        st.subheader("知识库")
        st.dataframe(knowledge_base, use_container_width=True)

    with tab5:
        st.subheader("材料文件")

        st.write("系统上传材料默认保存在 materials 文件夹。")

        material_files = []

        if os.path.exists(MATERIAL_DIR):
            for file in os.listdir(MATERIAL_DIR):
                file_path = os.path.join(MATERIAL_DIR, file)

                if os.path.isfile(file_path):
                    material_files.append({
                        "文件名": file,
                        "文件路径": file_path,
                        "文件大小KB": round(os.path.getsize(file_path) / 1024, 2),
                        "修改时间": datetime.fromtimestamp(
                            os.path.getmtime(file_path)
                        ).strftime("%Y-%m-%d %H:%M:%S")
                    })

        if len(material_files) == 0:
            st.info("当前 materials 文件夹中暂无上传材料。")
        else:
            material_df = pd.DataFrame(material_files)
            st.dataframe(material_df, use_container_width=True)	

# =========================
# 10. 数据表管理
# =========================
elif page == "数据表管理":
    st.title("数据表管理")

    tab1, tab2, tab3 = st.tabs(["指标库", "原始数据表", "证据链表"])

    with tab1:
        st.dataframe(indicators, use_container_width=True)

    with tab2:
        st.dataframe(raw_data, use_container_width=True)

    with tab3:
        st.dataframe(evidence, use_container_width=True)
