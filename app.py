"""
专利产业分类智能匹配平台 v2.0
==============================
纯 Python 全栈（Streamlit + SQLite/MySQL + DeepSeek AI）
功能：上传Excel → 存入数据库 → AI分析 → 结果入库 → 历史查询 → PDF关联
"""
import streamlit as st
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
import json
import re
import time
import requests
import os
import sqlite3
import pandas as pd
from io import BytesIO
from datetime import datetime

# ==================== 页面配置 ====================
st.set_page_config(
    page_title="专利产业分类智能匹配平台",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ==================== 样式 ====================
st.markdown("""
<style>
    .main-header { font-size: 2rem; font-weight: bold; color: #1f77b4; margin-bottom: 0.5rem; }
    .sub-header  { font-size: 1rem; color: #666; margin-bottom: 1.5rem; }
    .card        { background: #f8f9fa; border-radius: 10px; padding: 1.2rem 1rem; text-align: center; }
    .stat-number { font-size: 1.8rem; font-weight: bold; margin-bottom: 0.2rem; }
    .stat-label  { font-size: 0.8rem; color: #666; }
</style>
""", unsafe_allow_html=True)

# ====================================================================
# 第一部分：数据库层（SQLite — 可一键切换为 MySQL）
# ====================================================================

DB_PATH = "patent_platform.db"

# 切换 MySQL 时，把下面注释去掉，填上你的配置，然后 pip install pymysql
# import pymysql
# def get_connection():
#     return pymysql.connect(host="localhost", user="root", password="xxx",
#                            database="patent_db", charset="utf8mb4")

def get_connection():
    """获取数据库连接（当前用 SQLite，零安装）"""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row  # 让查询结果可以用 dict 方式访问
    conn.execute("PRAGMA journal_mode=WAL")  # 提高并发性能
    conn.execute("PRAGMA foreign_keys=ON")
    return conn


def init_database():
    """初始化所有数据库表（如果不存在则创建）"""
    conn = get_connection()
    cursor = conn.cursor()

    # 表1：专利元数据
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS patents (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            公开号             TEXT,
            标题               TEXT,
            摘要               TEXT,
            技术领域           TEXT,
            应用领域分类       TEXT,
            IPC分类号          TEXT,
            技术手段           TEXT,
            技术功效           TEXT,
            第一权利要求       TEXT,
            专利类型           TEXT,
            当前专利权人       TEXT,
            申请日             TEXT,
            pdf文件名          TEXT,
            pdf路径            TEXT,
            上传时间           DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # 表2：分析批次（每次点击"开始分析"算一个批次）
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS analysis_batches (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            批次名             TEXT,
            专利数量           INTEGER,
            分析时间           DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # 表3：分类结果（关联专利和分析批次）
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS classification_results (
            id                INTEGER PRIMARY KEY AUTOINCREMENT,
            patent_id         INTEGER,
            batch_id          INTEGER,
            匹配产业           TEXT,
            匹配度等级         TEXT,
            置信度             REAL,
            判断理由           TEXT,
            命中关键词         TEXT,
            二级目录匹配       TEXT,
            三级目录匹配       TEXT,
            是否人工复核       TEXT,
            复核原因           TEXT,
            分析时间           DATETIME DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (patent_id) REFERENCES patents(id),
            FOREIGN KEY (batch_id) REFERENCES analysis_batches(id)
        )
    """)

    conn.commit()
    conn.close()


def insert_patents_from_records(records, pdf_dir="测试14条专利原文本"):
    """
    将 Excel 解析出的专利记录批量插入数据库（去重：按公开号）
    同时自动匹配 PDF 文件
    """
    conn = get_connection()
    cursor = conn.cursor()

    # 扫描 PDF 目录
    pdf_map = {}  # 公开号 -> (文件名, 路径)
    if os.path.isdir(pdf_dir):
        for fname in os.listdir(pdf_dir):
            if fname.endswith('.pdf'):
                full_path = os.path.abspath(os.path.join(pdf_dir, fname))
                # 从文件名提取公开号（如 CN116494244B）
                match = re.search(r'(CN\d+[A-Z]?)', fname)
                if match:
                    pdf_map[match.group(1)] = (fname, full_path)

    inserted = 0
    for rec in records:
        公开号 = str(rec.get('公开(公告)号', '') or '')

        # 查重
        cursor.execute("SELECT id FROM patents WHERE 公开号=?", (公开号,))
        if cursor.fetchone():
            continue  # 已存在，跳过

        pdf_name, pdf_path = pdf_map.get(公开号, (None, None))

        cursor.execute("""
            INSERT INTO patents (公开号, 标题, 摘要, 技术领域, 应用领域分类,
                                 IPC分类号, 技术手段, 技术功效, 第一权利要求,
                                 专利类型, 当前专利权人, 申请日, pdf文件名, pdf路径)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            公开号,
            str(rec.get('标题', '') or ''),
            str(rec.get('摘要', '') or ''),
            str(rec.get('技术领域', '') or ''),
            str(rec.get('应用领域分类', '') or ''),
            str(rec.get('IPC分类号', '') or ''),
            str(rec.get('技术手段', '') or ''),
            str(rec.get('[标]技术功效短语', '') or ''),
            str(rec.get('第一权利要求', '') or ''),
            str(rec.get('专利类型', '') or ''),
            str(rec.get('[标]当前申请(专利权)人', '') or ''),
            str(rec.get('申请日', '') or ''),
            pdf_name,
            pdf_path,
        ))
        inserted += 1

    conn.commit()
    conn.close()
    return inserted


def create_batch(name, patent_count):
    """创建分析批次，返回 batch_id"""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        "INSERT INTO analysis_batches (批次名, 专利数量) VALUES (?, ?)",
        (name, patent_count)
    )
    batch_id = cursor.lastrowid
    conn.commit()
    conn.close()
    return batch_id


def insert_classification_result(patent_id, batch_id, result_json):
    """将单条 AI 分析结果存入数据库"""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO classification_results
            (patent_id, batch_id, 匹配产业, 匹配度等级, 置信度, 判断理由,
             命中关键词, 二级目录匹配, 三级目录匹配, 是否人工复核, 复核原因)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        patent_id,
        batch_id,
        result_json.get('匹配产业（十大舰队）', ''),
        result_json.get('匹配度等级', ''),
        result_json.get('置信度'),
        result_json.get('判断理由（详细）', ''),
        '|'.join(result_json.get('命中关键词', [])) if isinstance(result_json.get('命中关键词'), list) else str(result_json.get('命中关键词', '')),
        result_json.get('二级目录匹配', ''),
        result_json.get('三级目录匹配', ''),
        result_json.get('是否人工复核', ''),
        result_json.get('复核原因', ''),
    ))
    conn.commit()
    conn.close()


def get_patent_id_by_公开号(公开号):
    """根据公开号查 patent_id"""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT id FROM patents WHERE 公开号=?", (公开号,))
    row = cursor.fetchone()
    conn.close()
    return row['id'] if row else None


def get_all_patents():
    """获取所有专利"""
    conn = get_connection()
    df = pd.read_sql("SELECT * FROM patents ORDER BY id", conn)
    conn.close()
    return df


def get_all_results():
    """获取所有分类结果（含专利信息 + 批次信息）"""
    conn = get_connection()
    df = pd.read_sql("""
        SELECT p.公开号, p.标题, p.pdf文件名, p.pdf路径,
               r.匹配产业, r.匹配度等级, r.置信度, r.命中关键词,
               r.二级目录匹配, r.三级目录匹配, r.判断理由,
               r.是否人工复核, r.复核原因,
               b.批次名, r.分析时间 as 分析时间
        FROM classification_results r
        JOIN patents p ON r.patent_id = p.id
        JOIN analysis_batches b ON r.batch_id = b.id
        ORDER BY r.分析时间 DESC, p.id
    """, conn)
    conn.close()
    return df


def get_batch_history():
    """获取历史分析批次"""
    conn = get_connection()
    df = pd.read_sql("""
        SELECT b.id, b.批次名, b.专利数量, b.分析时间,
               COUNT(r.id) as 完成数,
               SUM(CASE WHEN r.匹配度等级='高匹配' THEN 1 ELSE 0 END) as 高匹配数,
               SUM(CASE WHEN r.匹配度等级='低匹配' THEN 1 ELSE 0 END) as 低匹配数,
               SUM(CASE WHEN r.匹配度等级='不匹配' THEN 1 ELSE 0 END) as 不匹配数
        FROM analysis_batches b
        LEFT JOIN classification_results r ON b.id = r.batch_id
        GROUP BY b.id
        ORDER BY b.分析时间 DESC
    """, conn)
    conn.close()
    return df


def get_db_stats():
    """数据库总体统计"""
    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("SELECT COUNT(*) FROM patents")
    total_patents = cursor.fetchone()[0]

    cursor.execute("SELECT COUNT(*) FROM analysis_batches")
    total_batches = cursor.fetchone()[0]

    cursor.execute("SELECT COUNT(*) FROM classification_results")
    total_results = cursor.fetchone()[0]

    cursor.execute("""
        SELECT 匹配度等级, COUNT(*) FROM classification_results
        GROUP BY 匹配度等级
    """)
    level_counts = {row[0]: row[1] for row in cursor.fetchall()}

    conn.close()
    return {
        'total_patents': total_patents,
        'total_batches': total_batches,
        'total_results': total_results,
        '高匹配': level_counts.get('高匹配', 0),
        '低匹配': level_counts.get('低匹配', 0),
        '不匹配': level_counts.get('不匹配', 0),
    }


# ====================================================================
# 第二部分：AI 核心逻辑（复用已验证代码）
# ====================================================================

def extract_prompt_template():
    """从 markdown 文件提取提示词模板"""
    md_path = "产业分类的匹配度判断方案.md"
    if not os.path.exists(md_path):
        return None
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    in_outer_block = False
    prompt_lines = []
    for line in lines:
        stripped = line.rstrip('\n').rstrip('\r')
        if stripped.startswith('```') and not in_outer_block:
            in_outer_block = True
            continue
        if in_outer_block:
            prompt_lines.append(line)
    prompt_text = ''.join(prompt_lines)
    input_marker = "# 输入专利信息"
    idx = prompt_text.find(input_marker)
    if idx >= 0:
        rest = prompt_text[idx:]
        end_idx = rest.rfind('```')
        if end_idx >= 0:
            prompt_text = prompt_text[:idx + end_idx]
    return prompt_text


def build_prompt(template, patent_data, fields_map):
    """用专利数据填充提示词模板中的变量"""
    prompt = template
    replacements = {
        '{title}': str(patent_data.get(fields_map['title'], '')),
        '{abstract}': str(patent_data.get(fields_map['abstract'], '')),
        '{tech_field}': str(patent_data.get(fields_map['tech_field'], '')),
        '{app_field}': str(patent_data.get(fields_map['app_field'], '')),
        '{ipc}': str(patent_data.get(fields_map['ipc'], '')),
        '{tech_means}': str(patent_data.get(fields_map['tech_means'], '')),
        '{tech_effect}': str(patent_data.get(fields_map['tech_effect'], '')),
        '{claim1}': str(patent_data.get(fields_map['claim1'], '')),
    }
    for var, value in replacements.items():
        prompt = prompt.replace(var, value)
    return prompt


def parse_llm_response(content):
    """多策略解析 LLM 返回的 JSON"""
    json_str = content.strip()
    json_match = re.search(r'```(?:json)?\s*\n?(.*?)\n?```', json_str, re.DOTALL)
    if json_match:
        json_str = json_match.group(1).strip()
    else:
        json_match = re.search(r'\{.*\}', json_str, re.DOTALL)
        if json_match:
            json_str = json_match.group(0)

    strategies = [
        ("直接解析", lambda s: json.loads(s)),
        ("中文引号修复", lambda s: json.loads(s.replace('“', '"').replace('”', '"'))),
    ]

    for name, parser in strategies:
        try:
            return parser(json_str), None
        except json.JSONDecodeError:
            continue

    try:
        result = extract_fields_regex(json_str)
        if result:
            return result, None
    except Exception:
        pass

    return None, "所有解析策略均失败"


def extract_fields_regex(text):
    """兜底方案：正则逐字段提取"""
    text = text.replace('“', '"').replace('”', '"')

    def get_str(key):
        pattern = r'"' + re.escape(key) + r'"\s*:\s*"([^"]*)"'
        m = re.search(pattern, text)
        return m.group(1) if m else None

    def get_num(key):
        pattern = r'"' + re.escape(key) + r'"\s*:\s*([0-9.]+)'
        m = re.search(pattern, text)
        return float(m.group(1)) if m else None

    def get_arr(key):
        pattern = r'"' + re.escape(key) + r'"\s*:\s*\[(.*?)\]'
        m = re.search(pattern, text, re.DOTALL)
        if m:
            return re.findall(r'"([^"]*)"', m.group(1))
        return None

    def get_long(key, next_keys):
        key_pattern = r'"' + re.escape(key) + r'"\s*:\s*"'
        m = re.search(key_pattern, text)
        if not m:
            return None
        start = m.end()
        remaining = text[start:]
        end_pos = len(remaining)
        for nk in next_keys:
            for pattern_fmt in [r'"\s*,\s*\n?\s*"' + re.escape(nk) + r'"\s*:',
                                r'"\s*\n?\s*"' + re.escape(nk) + r'"\s*:']:
                m_end = re.search(pattern_fmt, remaining)
                if m_end and m_end.start() < end_pos:
                    end_pos = m_end.start()
        value = remaining[:end_pos]
        value = re.sub(r'"\s*,?\s*$', '', value)
        value = value.replace('\\n', '\n').replace('\\t', '\t').replace('\\"', '"').replace('\\\\', '\\')
        return value

    result = {}
    for k in ['匹配产业（十大舰队）', '匹配度等级', '二级目录匹配', '三级目录匹配',
               '是否人工复核', '复核原因']:
        v = get_str(k)
        if v is not None:
            result[k] = v

    conf = get_num('置信度')
    if conf is not None:
        result['置信度'] = conf

    keywords = get_arr('命中关键词')
    if keywords is not None:
        result['命中关键词'] = keywords

    detail = get_long('判断理由（详细）',
                       ['命中关键词', '二级目录匹配', '三级目录匹配', '是否人工复核', '复核原因'])
    if detail is not None:
        result['判断理由（详细）'] = detail

    return result if result else None


def call_deepseek_api(prompt, api_key, model_name="deepseek-chat", max_retries=3):
    """调用 DeepSeek API"""
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }
    payload = {
        "model": model_name,
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.0,
        "max_tokens": 8192,
        "stream": False,
    }

    for attempt in range(max_retries):
        try:
            resp = requests.post(
                "https://api.deepseek.com/v1/chat/completions",
                headers=headers, json=payload, timeout=180
            )
            resp.raise_for_status()
            data = resp.json()
            content = data['choices'][0]['message']['content']
            result, parse_error = parse_llm_response(content)
            if result:
                return result, content, None
            else:
                raise json.JSONDecodeError(parse_error or "解析失败", content, 0)
        except requests.exceptions.RequestException as e:
            if attempt < max_retries - 1:
                time.sleep((attempt + 1) * 5)
            else:
                return None, None, str(e)
        except json.JSONDecodeError as e:
            if attempt < max_retries - 1:
                time.sleep((attempt + 1) * 3)
            else:
                return None, content, f"JSON解析失败: {e}"

    return None, None, "Max retries exceeded"


def read_patent_excel(file_bytes):
    """读取上传的 Excel，返回 headers 和记录列表"""
    wb = openpyxl.load_workbook(BytesIO(file_bytes))
    ws = wb.active
    headers = [c.value for c in ws[1]]
    records = []
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        rec = {}
        for i, cell in enumerate(row):
            if i < len(headers) and headers[i]:
                rec[headers[i]] = cell.value
        records.append(rec)
    return headers, records


def generate_result_excel(headers, results):
    """生成格式化的结果 Excel"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "产业分类匹配度结果"

    FILL_HIGH = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    FILL_LOW = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
    FILL_NONE = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    FILL_FAIL = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
    FILL_HEADER = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    FONT_HEADER = Font(bold=True, color='FFFFFF', size=10)

    new_fields = [
        '匹配产业（十大舰队）', '匹配度等级', '置信度',
        '命中关键词', '二级目录匹配', '三级目录匹配',
        '是否人工复核', '复核原因', '判断理由（详细）', 'API调用状态'
    ]

    all_headers = list(headers) + new_fields

    for col_idx, h in enumerate(all_headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=str(h) if h else '')
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER

    for row_idx, rec in enumerate(results, 2):
        for col_idx, h in enumerate(all_headers, 1):
            val = rec.get(h, '')
            if val is None:
                val = ''
            if isinstance(val, str) and len(val) > 32000:
                val = val[:32000] + '...[截断]'
            ws.cell(row=row_idx, column=col_idx, value=val)

        match_level = rec.get('匹配度等级', '')
        is_fail = '失败' in str(rec.get('API调用状态', ''))
        if is_fail:
            row_fill = FILL_FAIL
        elif match_level == '高匹配':
            row_fill = FILL_HIGH
        elif match_level == '低匹配':
            row_fill = FILL_LOW
        elif match_level == '不匹配':
            row_fill = FILL_NONE
        else:
            row_fill = None

        if row_fill:
            for c in range(1, len(all_headers) + 1):
                ws.cell(row=row_idx, column=c).fill = row_fill

    for col_idx, h in enumerate(all_headers, 1):
        if h in ('判断理由（详细）', '摘要', '第一权利要求'):
            ws.column_dimensions[get_column_letter(col_idx)].width = 40
        elif h in ('匹配产业（十大舰队）',):
            ws.column_dimensions[get_column_letter(col_idx)].width = 24
        else:
            ws.column_dimensions[get_column_letter(col_idx)].width = 18

    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f"A1:{get_column_letter(len(all_headers))}{len(results) + 1}"

    ws_l = wb.create_sheet("图例说明")
    legend = [
        ["颜色", "含义", "说明"],
        ["绿色", "高匹配", "专利与对应产业高度相关"],
        ["黄色", "低匹配", "专利与产业有一定关联"],
        ["红色", "不匹配", "与十大舰队无明显关联"],
        ["灰色", "调用失败", "API调用异常"],
    ]
    for r, row_data in enumerate(legend, 1):
        for c, val in enumerate(row_data, 1):
            ws_l.cell(row=r, column=c, value=val)
            if r == 1:
                ws_l.cell(row=r, column=c).fill = FILL_HEADER
                ws_l.cell(row=r, column=c).font = FONT_HEADER

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ====================================================================
# 第三部分：页面路由
# ====================================================================

# 初始化数据库（启动时自动建表）
init_database()

# 侧边栏导航
with st.sidebar:
    st.markdown("## 📊 专利匹配平台")
    st.divider()

    page = st.radio(
        "导航",
        ["🚀 新建分析", "📋 历史记录", "📁 PDF管理", "📊 数据统计"],
        label_visibility="collapsed"
    )

    st.divider()
    st.caption(f"数据库: {DB_PATH}")
    st.caption(f"数据库引擎: SQLite（可切换MySQL）")

# ====================================================================
# 页面1：新建分析
# ====================================================================

if page == "🚀 新建分析":
    st.markdown('<div class="main-header">🚀 新建分析</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">上传专利Excel → AI自动匹配十大产业舰队 → 结果入库</div>', unsafe_allow_html=True)

    # 侧边栏配置
    with st.sidebar:
        st.subheader("⚙️ 分析配置")

        api_key = st.text_input(
            "DeepSeek API Key",
            type="password",
            placeholder="sk-xxxxxxxxxxxxxxxx",
            help="从 platform.deepseek.com 获取"
        )

        uploaded_file = st.file_uploader(
            "📁 上传专利 Excel 文件",
            type=["xlsx"]
        )

        pdf_dir = st.text_input(
            "📂 PDF 原文目录",
            value="测试14条专利原文本",
            help="输入包含专利PDF文件的目录路径"
        )

        if os.path.exists("产业分类的匹配度判断方案.md"):
            st.success("✅ Prompt 模板已就绪")

    # 主区域
    if uploaded_file:
        try:
            file_bytes = uploaded_file.read()
            headers, records = read_patent_excel(file_bytes)
            st.success(f"✅ 读取到 {len(records)} 条专利记录，{len(headers)} 个字段")

            # 展示数据预览
            with st.expander("📋 数据预览"):
                preview_df = pd.DataFrame(records)
                show_cols = [c for c in ['公开(公告)号', '标题', 'IPC分类号', '专利类型'] if c in preview_df.columns]
                st.dataframe(preview_df[show_cols] if show_cols else preview_df, use_container_width=True)
        except Exception as e:
            st.error(f"读取文件失败: {e}")
            records = []
            headers = []
    else:
        records = []
        headers = []

    # 开始分析按钮
    can_start = uploaded_file and api_key
    start_btn = st.button("🚀 开始分析", type="primary", disabled=not can_start, use_container_width=True)

    if not can_start:
        st.info("👈 请在左侧上传 Excel 并填写 API Key")

    if start_btn and records:
        template = extract_prompt_template()
        if not template:
            st.error("无法加载提示词模板")
            st.stop()

        # Step 1: 入库
        st.subheader("📥 Step 1: 数据入库")
        with st.spinner("正在将专利数据导入数据库..."):
            n_inserted = insert_patents_from_records(records, pdf_dir)
            batch_id = create_batch(
                f"分析_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
                len(records)
            )
        st.success(f"入库完成: 新增 {n_inserted} 条（跳过 {len(records) - n_inserted} 条重复）")

        # Step 2: AI 分析
        st.subheader("🤖 Step 2: AI 分析")
        fields_map = {
            'title': '标题', 'abstract': '摘要', 'tech_field': '技术领域',
            'app_field': '应用领域分类', 'ipc': 'IPC分类号',
            'tech_means': '技术手段', 'tech_effect': '[标]技术功效短语',
            'claim1': '第一权利要求',
        }

        progress_bar = st.progress(0)
        status_text = st.empty()
        THRESHOLD = 0.5
        results = []
        success_count = 0

        for idx, rec in enumerate(records):
            title = str(rec.get('标题', '未知'))
            公开号 = str(rec.get('公开(公告)号', ''))

            progress_bar.progress((idx) / len(records))
            status_text.markdown(f"🔍 **[{idx+1}/{len(records)}]** {title[:60]}...")

            prompt = build_prompt(template, rec, fields_map)
            result_json, raw_response, error = call_deepseek_api(prompt, api_key)

            result_row = dict(rec)
            if result_json:
                result_row['匹配产业（十大舰队）'] = result_json.get('匹配产业（十大舰队）', '')
                result_row['匹配度等级'] = result_json.get('匹配度等级', '')
                result_row['置信度'] = result_json.get('置信度', '')
                result_row['判断理由（详细）'] = result_json.get('判断理由（详细）', '')
                result_row['命中关键词'] = '|'.join(result_json.get('命中关键词', [])) if isinstance(result_json.get('命中关键词'), list) else str(result_json.get('命中关键词', ''))
                result_row['二级目录匹配'] = result_json.get('二级目录匹配', '')
                result_row['三级目录匹配'] = result_json.get('三级目录匹配', '')
                result_row['API调用状态'] = '成功'
                success_count += 1

                # 复核逻辑
                level = result_json.get('匹配度等级', '')
                conf = result_json.get('置信度')
                is_no_match = (level == '不匹配')
                if not is_no_match and conf is not None and float(conf) < THRESHOLD:
                    result_row['是否人工复核'] = '是'
                    result_row['复核原因'] = f'置信度({float(conf)})低于{THRESHOLD}，需人工复核'
                else:
                    result_row['是否人工复核'] = '否'
                    result_row['复核原因'] = '无需复核' if not is_no_match else '匹配度为"不匹配"，根据规则无需复核'

                # 存入数据库
                patent_id = get_patent_id_by_公开号(公开号)
                if patent_id:
                    insert_classification_result(patent_id, batch_id, result_row)
            else:
                for f in ['匹配产业（十大舰队）', '匹配度等级', '置信度', '判断理由（详细）',
                           '命中关键词', '二级目录匹配', '三级目录匹配']:
                    result_row[f] = ''
                result_row['是否人工复核'] = ''
                result_row['复核原因'] = ''
                result_row['API调用状态'] = f'失败: {error}'

            results.append(result_row)

            if idx < len(records) - 1:
                time.sleep(0.5)

        progress_bar.progress(1.0)
        status_text.markdown(f"✅ **分析完成！成功 {success_count}/{len(records)}**")

        # 统计卡片
        st.divider()
        st.subheader("📊 本次分析统计")
        high_count = sum(1 for r in results if r.get('匹配度等级') == '高匹配')
        low_count = sum(1 for r in results if r.get('匹配度等级') == '低匹配')
        no_match_count = sum(1 for r in results if r.get('匹配度等级') == '不匹配')
        review_count = sum(1 for r in results if r.get('是否人工复核') == '是')

        c1, c2, c3, c4, c5, c6 = st.columns(6)
        c1.markdown(f'<div class="card"><div class="stat-number">{len(records)}</div><div class="stat-label">📋 总数</div></div>', unsafe_allow_html=True)
        c2.markdown(f'<div class="card"><div class="stat-number" style="color:green">{high_count}</div><div class="stat-label">🟢 高匹配</div></div>', unsafe_allow_html=True)
        c3.markdown(f'<div class="card"><div class="stat-number" style="color:#b8860b">{low_count}</div><div class="stat-label">🟡 低匹配</div></div>', unsafe_allow_html=True)
        c4.markdown(f'<div class="card"><div class="stat-number" style="color:red">{no_match_count}</div><div class="stat-label">🔴 不匹配</div></div>', unsafe_allow_html=True)
        c5.markdown(f'<div class="card"><div class="stat-number" style="color:orange">{review_count}</div><div class="stat-label">⚠️ 需复核</div></div>', unsafe_allow_html=True)
        c6.markdown(f'<div class="card"><div class="stat-number">{success_count}</div><div class="stat-label">✅ 成功</div></div>', unsafe_allow_html=True)

        # 结果表格
        st.divider()
        st.subheader("📋 结果详情")
        result_df = pd.DataFrame(results)
        show_cols = [c for c in ['公开(公告)号', '标题', '匹配产业（十大舰队）', '匹配度等级', '置信度', '是否人工复核'] if c in result_df.columns]
        st.dataframe(result_df[show_cols], use_container_width=True, height=400)

        # 下载
        excel_bytes = generate_result_excel(headers, results)
        st.download_button(
            "📥 下载 Excel（含格式化着色）",
            data=excel_bytes,
            file_name=f"专利匹配结果_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

        st.info("💾 所有分析结果已自动存入数据库，可在「历史记录」中查看")

# ====================================================================
# 页面2：历史记录
# ====================================================================

elif page == "📋 历史记录":
    st.markdown('<div class="main-header">📋 历史记录</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">查看所有历史分析结果（从数据库读取）</div>', unsafe_allow_html=True)

    # 批次历史
    st.subheader("📦 分析批次")
    batch_df = get_batch_history()

    if not batch_df.empty:
        for _, batch in batch_df.iterrows():
            with st.expander(
                f"批次 #{batch['id']} — {batch['批次名']} — "
                f"{batch['分析时间'][:19] if batch['分析时间'] else 'N/A'} — "
                f"高{batch['高匹配数']} / 低{batch['低匹配数']} / 不{batch['不匹配数']}"
            ):
                conn = get_connection()
                detail_df = pd.read_sql("""
                    SELECT p.公开号, p.标题, r.匹配产业, r.匹配度等级, r.置信度, r.是否人工复核
                    FROM classification_results r
                    JOIN patents p ON r.patent_id = p.id
                    WHERE r.batch_id = ?
                    ORDER BY r.id
                """, conn, params=(int(batch['id']),))
                conn.close()
                st.dataframe(detail_df, use_container_width=True)
    else:
        st.info("暂无历史分析记录。请先在「新建分析」中执行一次分析。")

    # 全部结果
    st.divider()
    st.subheader("🔍 全部结果查询")
    all_results = get_all_results()

    if not all_results.empty:
        # 筛选器
        col1, col2, col3 = st.columns(3)
        with col1:
            filter_level = st.multiselect("匹配度等级", ["高匹配", "低匹配", "不匹配"])
        with col2:
            filter_industry = st.multiselect("匹配产业", sorted(all_results['匹配产业'].dropna().unique()))
        with col3:
            search_title = st.text_input("标题搜索", placeholder="输入关键词...")

        df_filtered = all_results.copy()
        if filter_level:
            df_filtered = df_filtered[df_filtered['匹配度等级'].isin(filter_level)]
        if filter_industry:
            df_filtered = df_filtered[df_filtered['匹配产业'].isin(filter_industry)]
        if search_title:
            df_filtered = df_filtered[df_filtered['标题'].str.contains(search_title, na=False)]

        st.metric("查询结果", f"{len(df_filtered)} 条")
        st.dataframe(df_filtered, use_container_width=True, height=500)
    else:
        st.info("暂无分类结果。请先在「新建分析」中执行分析。")

# ====================================================================
# 页面3：PDF 管理
# ====================================================================

elif page == "📁 PDF管理":
    st.markdown('<div class="main-header">📁 PDF 原文管理</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">专利PDF原件索引 — 数据库存路径，文件保留在原目录</div>', unsafe_allow_html=True)

    # 扫描 PDF
    pdf_dir = "测试14条专利原文本"
    if os.path.isdir(pdf_dir):
        pdf_files = [f for f in os.listdir(pdf_dir) if f.endswith('.pdf')]
    else:
        pdf_files = []

    # 从数据库获取专利
    patents_df = get_all_patents()

    col1, col2 = st.columns(2)
    with col1:
        st.metric("📂 PDF 目录文件数", len(pdf_files))
    with col2:
        has_pdf = patents_df['pdf文件名'].notna().sum() if not patents_df.empty else 0
        st.metric("🔗 已关联到专利", int(has_pdf))

    st.divider()

    if not patents_df.empty:
        st.subheader("专利-PDF 关联情况")

        # 构建展示数据
        display_data = []
        for _, p in patents_df.iterrows():
            公开号 = p['公开号']
            pdf_name = p['pdf文件名']
            pdf_path = p['pdf路径']
            title = str(p['标题'] or '')

            if pdf_name:
                status = "✅"
                status_text = "已关联"
            else:
                status = "❌"
                status_text = "未找到"

            display_data.append({
                '状态': status,
                '公开号': 公开号,
                '标题': title[:60] + ('...' if len(title) > 60 else ''),
                'PDF文件': pdf_name or '-',
                '关联': status_text
            })

        display_df = pd.DataFrame(display_data)
        st.dataframe(display_df, use_container_width=True, height=500)

        # 查看 PDF 内容提示
        st.info("💡 数据库只存储 PDF 的**文件路径**，不存储文件内容。点击查看时会用系统默认 PDF 阅读器打开。")
    else:
        st.info("数据库中没有专利记录。请先在「新建分析」中上传 Excel。")

# ====================================================================
# 页面4：数据统计
# ====================================================================

elif page == "📊 数据统计":
    st.markdown('<div class="main-header">📊 数据统计</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">数据库整体概览</div>', unsafe_allow_html=True)

    stats = get_db_stats()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("📋 专利总数", stats['total_patents'])
    c2.metric("📦 分析批次", stats['total_batches'])
    c3.metric("🤖 分析结果", stats['total_results'])
    c4.metric("📂 数据库文件", f"{os.path.getsize(DB_PATH)/1024:.1f} KB" if os.path.exists(DB_PATH) else "N/A")

    st.divider()

    if stats['total_results'] > 0:
        col1, col2 = st.columns(2)

        with col1:
            st.subheader("匹配度分布")
            dist_df = pd.DataFrame({
                '等级': ['高匹配', '低匹配', '不匹配'],
                '数量': [stats['高匹配'], stats['低匹配'], stats['不匹配']]
            })
            st.bar_chart(dist_df.set_index('等级'))

        with col2:
            st.subheader("产业分布")
            conn = get_connection()
            industry_df = pd.read_sql("""
                SELECT 匹配产业, COUNT(*) as 数量
                FROM classification_results
                GROUP BY 匹配产业
                ORDER BY 数量 DESC
            """, conn)
            conn.close()
            if not industry_df.empty:
                st.bar_chart(industry_df.set_index('匹配产业'))
            else:
                st.info("暂无数据")

    else:
        st.info("暂无分析数据。请先在「新建分析」中执行一次分析。")

    # 数据库技术说明
    with st.expander("🛠️ 数据库技术说明"):
        st.markdown("""
        ### 当前配置
        - **引擎**：SQLite（Python 内置，零安装）
        - **文件**：`patent_platform.db`（项目目录下）
        - **表结构**：3张表

        ### 三张表的设计

        | 表名 | 用途 | 关键字段 |
        |------|------|------|
        | `patents` | 专利元数据 | 公开号, 标题, 摘要, IPC, pdf路径... |
        | `analysis_batches` | 分析批次 | 批次名, 专利数量, 分析时间 |
        | `classification_results` | AI分类结果 | 匹配产业, 匹配度等级, 置信度, 判断理由... |

        ### 切换 MySQL 的方法
        ```python
        # 1. pip install pymysql
        # 2. 在 app.py 中找到 get_connection() 函数
        # 3. 替换为：
        import pymysql
        def get_connection():
            return pymysql.connect(
                host="localhost", user="root", password="你的密码",
                database="patent_db", charset="utf8mb4"
            )
        ```
        ### Python 连接 MySQL 的方法总结

        | 库 | 适用场景 |
        |------|------|
        | `pymysql` | 轻量纯Python，与标准库用法一致 |
        | `mysql-connector-python` | Oracle官方驱动 |
        | `sqlalchemy` | ORM框架，大项目首选，配合pandas直接 to_sql() |
        | `pandas + sqlalchemy` | 一行 `df.to_sql()` Excel直接入库 |

        ### PDF 存储策略说明
        - **数据库**：只存 `pdf文件名` 和 `pdf路径` 两个字符串
        - **文件本体**：保留在原始目录 `测试14条专利原文本/` 下
        - **原因**：PDF是二进制大文件（1-3MB），存数据库会导致数据库膨胀、查询变慢
        - **关联方式**：从PDF文件名中提取公开号（如 `CN116494244B`），与专利记录的公开号字段匹配
        """)
