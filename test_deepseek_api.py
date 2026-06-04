"""
DeepSeek API 批量测试脚本
对14条专利逐一调用 DeepSeek API 进行产业分类匹配度判断，
输出包含所有原始字段 + 分类结果的 Excel 文件。
"""
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
import json
import re
import time
import requests
import sys
import os

# ============ 配置 ============
DEEPSEEK_API_KEY = "sk-325aaf0aca4b4cda83d14a5230accbf3"
DEEPSEEK_API_URL = "https://api.deepseek.com/v1/chat/completions"
MODEL_NAME = "deepseek-chat"
TEMPERATURE = 0.0
MAX_RETRIES = 3
INPUT_XLSX = "测试14条题录数据.XLSX"
PROMPT_MD = "产业分类的匹配度判断方案.md"
OUTPUT_XLSX = "14条专利_产业分类匹配度结果.xlsx"

# ============ 1. 提取提示词模板 ============
def extract_prompt_template(md_path):
    """从 markdown 文件中提取提示词模板"""
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    # 找到第一个 ``` 和对应的闭合 ```
    # 提示词模板在第一个 ``` 代码块中（第9行开始，第596行结束）
    in_outer_block = False
    depth = 0
    prompt_lines = []

    for line in lines:
        stripped = line.rstrip('\n').rstrip('\r')

        if stripped.startswith('```') and not in_outer_block:
            in_outer_block = True
            continue

        if in_outer_block:
            # 处理嵌套的 ``` 块（如 ```json）
            if stripped.startswith('```'):
                depth += 1
                prompt_lines.append(line)  # 保留嵌套的 ```
                continue
            if depth > 0 and stripped.strip() == '':
                # 检查是否是嵌套块的结束 - 简单地用 ``` 计数
                pass

            prompt_lines.append(line)

    # 后处理：找到提示词结束位置（在输入字段之后的 ```）
    # 反向查找最后一个独立的 ``` 行（前面没有 json 等语言标识）
    # 提示词结束在 "权利要求1：{claim1}" 之后
    prompt_text = ''.join(prompt_lines)

    # 找到 "# 输入专利信息" 之后的 ``` 作为结束标记
    input_marker = "# 输入专利信息"
    idx = prompt_text.find(input_marker)
    if idx >= 0:
        # 从输入标记之后找到第一个 ```
        rest = prompt_text[idx:]
        # 找到结束的 ```
        end_idx = rest.rfind('```')
        if end_idx >= 0:
            prompt_text = prompt_text[:idx + end_idx]

    return prompt_text


def build_prompt(template, patent_data, fields_map):
    """用专利数据填充提示词模板中的变量"""
    prompt = template

    # 替换变量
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


# ============ 2. 调用 DeepSeek API ============
def parse_llm_response(content):
    """
    多策略解析 LLM 返回的 JSON，在 API 调用阶段就解决中文引号问题。
    返回 (result_dict, error_msg)。
    """
    # Step 1: 提取 JSON 文本（去除 markdown 代码块）
    json_str = content.strip()
    json_match = re.search(r'```(?:json)?\s*\n?(.*?)\n?```', json_str, re.DOTALL)
    if json_match:
        json_str = json_match.group(1).strip()
    else:
        json_match = re.search(r'\{.*\}', json_str, re.DOTALL)
        if json_match:
            json_str = json_match.group(0)

    strategies = [
        # 策略1: 直接解析（标准 JSON）
        ("直接解析", lambda s: json.loads(s)),
        # 策略2: 替换中文引号后解析
        ("中文引号修复", lambda s: json.loads(s.replace('“', '"').replace('”', '"'))),
    ]

    for name, parser in strategies:
        try:
            result = parser(json_str)
            return result, None
        except json.JSONDecodeError:
            continue

    # 策略3: 正则逐字段提取（最后兜底）
    try:
        result = extract_fields_regex(json_str)
        if result:
            return result, None
    except Exception:
        pass

    return None, "所有解析策略均失败"


def extract_fields_regex(text):
    """兜底方案：正则逐字段提取所有 8 个输出字段。"""
    # 统一引号
    text = text.replace('“', '"').replace('”', '"')

    def get_str(key):
        """提取简单字符串字段"""
        pattern = r'"' + re.escape(key) + r'"\s*:\s*"([^"]*)"'
        m = re.search(pattern, text)
        return m.group(1) if m else None

    def get_num(key):
        """提取数值字段"""
        pattern = r'"' + re.escape(key) + r'"\s*:\s*([0-9.]+)'
        m = re.search(pattern, text)
        return float(m.group(1)) if m else None

    def get_arr(key):
        """提取数组字段（命中关键词）"""
        pattern = r'"' + re.escape(key) + r'"\s*:\s*\[(.*?)\]'
        m = re.search(pattern, text, re.DOTALL)
        if m:
            items = re.findall(r'"([^"]*)"', m.group(1))
            return items
        return None

    def get_long(key, next_keys):
        """
        提取长文本字段（判断理由）。
        从 key 的 value 开始，到下一个字段 key 或 JSON 结束为止。
        """
        # 找到 "key": " 的起始位置
        key_pattern = r'"' + re.escape(key) + r'"\s*:\s*"'
        m = re.search(key_pattern, text)
        if not m:
            return None
        start = m.end()

        # 找到该值的结束位置：在剩余文本中搜索下一个字段名
        remaining = text[start:]
        end_patterns = []
        for nk in next_keys:
            end_patterns.append(r'"\s*,\s*\n?\s*"' + re.escape(nk) + r'"\s*:')
            end_patterns.append(r'"\s*\n?\s*"' + re.escape(nk) + r'"\s*:')

        end_pos = len(remaining)
        for ep in end_patterns:
            m_end = re.search(ep, remaining)
            if m_end and m_end.start() < end_pos:
                end_pos = m_end.start()

        # end_pos 现在指向结束的 " 之前
        value = remaining[:end_pos]
        # 去掉尾部可能残留的引号和逗号
        value = re.sub(r'"\s*,?\s*$', '', value)
        # 反转义
        value = value.replace('\\n', '\n').replace('\\t', '\t').replace('\\"', '"').replace('\\\\', '\\')
        return value

    result = {}

    # 简单字符串字段
    for k in ['匹配产业（十大舰队）', '匹配度等级', '二级目录匹配', '三级目录匹配',
               '是否人工复核', '复核原因']:
        v = get_str(k)
        if v is not None:
            result[k] = v

    # 数值字段
    conf = get_num('置信度')
    if conf is not None:
        result['置信度'] = conf

    # 数组字段
    keywords = get_arr('命中关键词')
    if keywords is not None:
        result['命中关键词'] = keywords

    # 长文本字段（后面跟着的字段名列表）
    detail = get_long('判断理由（详细）',
                       ['命中关键词', '二级目录匹配', '三级目录匹配', '是否人工复核', '复核原因'])
    if detail is not None:
        result['判断理由（详细）'] = detail

    return result if result else None


def call_deepseek_api(prompt, retries=MAX_RETRIES):
    """调用 DeepSeek API，返回解析后的 JSON（内置中文引号修复）"""
    headers = {
        "Authorization": f"Bearer {DEEPSEEK_API_KEY}",
        "Content-Type": "application/json",
    }

    payload = {
        "model": MODEL_NAME,
        "messages": [
            {"role": "user", "content": prompt}
        ],
        "temperature": TEMPERATURE,
        "max_tokens": 8192,  # 增大以容纳完整JSON输出
        "stream": False,
    }

    for attempt in range(retries):
        try:
            print(f"  API 调用中 (尝试 {attempt+1}/{retries})...", end=" ", flush=True)
            resp = requests.post(DEEPSEEK_API_URL, headers=headers, json=payload, timeout=180)
            resp.raise_for_status()

            data = resp.json()
            content = data['choices'][0]['message']['content']

            # 多策略解析（内置中文引号修复）
            result, parse_error = parse_llm_response(content)
            if result:
                print("OK 成功")
                return result, content, None
            else:
                raise json.JSONDecodeError(parse_error or "解析失败", content, 0)

        except requests.exceptions.RequestException as e:
            print(f"ERR 网络错误: {e}")
            if attempt < retries - 1:
                wait_time = (attempt + 1) * 5
                print(f"  等待 {wait_time} 秒后重试...")
                time.sleep(wait_time)
            else:
                return None, content if 'content' in dir() else None, str(e)

        except json.JSONDecodeError as e:
            print(f"ERR JSON 解析错误: {e}")
            if attempt < retries - 1:
                wait_time = (attempt + 1) * 3
                print(f"  等待 {wait_time} 秒后重试...")
                time.sleep(wait_time)
            else:
                return None, content, f"JSON解析失败: {e}"

    return None, None, "Max retries exceeded"


# ============ 3. 读取专利数据 ============
def read_patent_data(xlsx_path):
    """从 XLSX 读取所有专利数据，返回 headers 和记录列表"""
    wb = openpyxl.load_workbook(xlsx_path)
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


# ============ 4. 主流程 ============
def main():
    print("=" * 70)
    print("DeepSeek API 产业分类匹配度批量测试")
    print("=" * 70)

    # 读取数据
    print("\n[1/4] 读取专利数据...")
    headers, records = read_patent_data(INPUT_XLSX)
    print(f"  读取到 {len(records)} 条专利记录")
    print(f"  原字段数: {len(headers)}")

    # 提取提示词
    print("\n[2/4] 构建提示词模板...")
    prompt_template = extract_prompt_template(PROMPT_MD)
    print(f"  提示词长度: {len(prompt_template)} 字符")

    # 字段映射: JSON key -> XLSX column header
    fields_map = {
        'title': '标题',
        'abstract': '摘要',
        'tech_field': '技术领域',
        'app_field': '应用领域分类',
        'ipc': 'IPC分类号',
        'tech_means': '技术手段',
        'tech_effect': '[标]技术功效短语',
        'claim1': '第一权利要求',
    }

    # 测试
    print("\n[3/4] 开始批量 API 测试...")
    results = []

    for idx, rec in enumerate(records):
        title = rec.get('标题', '未知')
        patent_id = rec.get('公开(公告)号', f'专利{idx+1}')
        print(f"\n--- [{idx+1}/{len(records)}] {patent_id}: {title[:50]}... ---")

        # 构建提示词
        prompt = build_prompt(prompt_template, rec, fields_map)

        # 调用 API
        result_json, raw_response, error = call_deepseek_api(prompt)

        # 收集结果
        result_row = dict(rec)  # 保留所有原始字段

        if result_json:
            result_row['匹配产业（十大舰队）'] = result_json.get('匹配产业（十大舰队）', '')
            result_row['匹配度等级'] = result_json.get('匹配度等级', '')
            result_row['置信度'] = result_json.get('置信度', '')
            result_row['判断理由（详细）'] = result_json.get('判断理由（详细）', '')
            result_row['命中关键词'] = '|'.join(result_json.get('命中关键词', []))
            result_row['二级目录匹配'] = result_json.get('二级目录匹配', '')
            result_row['三级目录匹配'] = result_json.get('三级目录匹配', '')
            result_row['是否人工复核'] = result_json.get('是否人工复核', '')
            result_row['复核原因'] = result_json.get('复核原因', '')
            result_row['API调用状态'] = '成功'
        else:
            result_row['匹配产业（十大舰队）'] = ''
            result_row['匹配度等级'] = ''
            result_row['置信度'] = ''
            result_row['判断理由（详细）'] = ''
            result_row['命中关键词'] = ''
            result_row['二级目录匹配'] = ''
            result_row['三级目录匹配'] = ''
            result_row['是否人工复核'] = ''
            result_row['复核原因'] = ''
            result_row['API调用状态'] = f'失败: {error}'
            result_row['API原始响应'] = raw_response if raw_response else ''  # 保存完整原始响应用于兜底恢复

        results.append(result_row)

        # 打印结果摘要
        if result_json:
            print(f"  → 产业: {result_json.get('匹配产业（十大舰队）', 'N/A')}")
            print(f"  → 等级: {result_json.get('匹配度等级', 'N/A')}")
            print(f"  → 置信度: {result_json.get('置信度', 'N/A')}")
            print(f"  → 复核: {result_json.get('是否人工复核', 'N/A')}")
        else:
            print(f"  → 调用失败: {error}")

        # 避免请求过快
        if idx < len(records) - 1:
            time.sleep(1)

    # ================================================================
    # [4/5] 更新复核标记（按新规则）
    # ================================================================
    print(f"\n[4/5] 更新复核标记...")
    THRESHOLD = 0.5
    review_updated = 0
    new_fields = [
        '匹配产业（十大舰队）', '匹配度等级', '置信度',
        '命中关键词', '二级目录匹配', '三级目录匹配',
        '是否人工复核', '复核原因', '判断理由（详细）',
        'API调用状态',
    ]
    # 如果有失败的，加 API原始响应 列
    has_raw = any(r.get('API原始响应') for r in results)
    if has_raw:
        new_fields.append('API原始响应')

    for rec in results:
        level = rec.get('匹配度等级', '')
        conf = rec.get('置信度')
        api_status = rec.get('API调用状态', '')
        is_no_match = (level == '不匹配')
        need_review = False
        reason_parts = []

        if not is_no_match:
            if conf != '' and conf is not None:
                try:
                    if float(conf) < THRESHOLD:
                        need_review = True
                        reason_parts.append(f'置信度({float(conf)})低于{THRESHOLD}')
                except (ValueError, TypeError):
                    pass

        if '失败' in str(api_status):
            need_review = True
            reason_parts.append('API调用失败')

        if need_review and not is_no_match:
            rec['是否人工复核'] = '是'
            if not rec.get('复核原因') or rec['复核原因'] in ('无需复核', ''):
                rec['复核原因'] = '; '.join(reason_parts) + '，需人工复核'
            review_updated += 1

        if is_no_match:
            rec['是否人工复核'] = '否'
            if '失败' in str(api_status):
                rec['复核原因'] = '匹配度为"不匹配"，API调用失败但不需复核'
            elif not rec.get('复核原因') or rec['复核原因'] in ('', '无需复核'):
                rec['复核原因'] = '匹配度为"不匹配"，根据规则无需复核'

    print(f"  复核标记更新: {review_updated} 条需复核")

    # ================================================================
    # [5/5] 生成格式化 Excel
    # ================================================================
    print(f"\n[5/5] 生成格式化 Excel: {OUTPUT_XLSX}")

    # 删除可能被锁的旧文件，重试不同文件名
    final_output = OUTPUT_XLSX
    if os.path.exists(final_output):
        try:
            os.remove(final_output)
        except PermissionError:
            base, ext = os.path.splitext(final_output)
            final_output = base + '_new' + ext
            print(f"  原文件被占用，改用: {final_output}")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "产业分类匹配度结果"

    # ---- 样式定义 ----
    FILL_HIGH   = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
    FILL_LOW    = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
    FILL_NONE   = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    FILL_FAIL   = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
    FILL_REVIEW = PatternFill(start_color='F4B183', end_color='F4B183', fill_type='solid')
    FILL_HEADER = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')

    FONT_HEADER = Font(bold=True, color='FFFFFF', size=10)
    FONT_HIGH   = Font(bold=True, color='006100', size=11)
    FONT_LOW    = Font(bold=True, color='9C6500', size=11)
    FONT_NONE   = Font(bold=True, color='9C0006', size=11)
    FONT_REVIEW = Font(bold=True, color='9C0006', size=11)
    FONT_FAIL   = Font(bold=True, color='9C0006', size=10)

    # ---- 构建表头 ----
    all_headers = list(headers) + new_fields
    for col_idx, h in enumerate(all_headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=str(h) if h else '')
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER

    # ---- 计算列索引（1-based） ----
    col_match_level = len(headers) + 2   # 匹配度等级在新字段的第2列
    col_confidence  = len(headers) + 3   # 置信度在新字段的第3列
    col_api_status  = len(headers) + 10  # API调用状态
    col_manual      = len(headers) + 8   # 是否人工复核

    # ---- 写入数据 + 着色 ----
    for row_idx, rec in enumerate(results, 2):
        for col_idx, h in enumerate(all_headers, 1):
            val = rec.get(h, '')
            if val is None:
                val = ''
            if isinstance(val, str) and len(val) > 32000:
                val = val[:32000] + '...[截断]'
            ws.cell(row=row_idx, column=col_idx, value=val)

        # 确定行颜色
        match_level = rec.get('匹配度等级', '')
        confidence  = rec.get('置信度', '')
        api_status  = rec.get('API调用状态', '')
        is_fail = '失败' in str(api_status)
        is_no_match = (str(match_level).strip() == '不匹配')
        is_low_conf = False
        if confidence != '' and confidence is not None and not is_no_match:
            try:
                is_low_conf = float(confidence) < THRESHOLD
            except (ValueError, TypeError):
                pass

        row_fill = None
        if is_fail:
            row_fill = FILL_FAIL
        elif is_low_conf:
            row_fill = FILL_REVIEW
        elif match_level == '高匹配':
            row_fill = FILL_HIGH
        elif match_level == '低匹配':
            row_fill = FILL_LOW
        elif match_level == '不匹配':
            row_fill = FILL_NONE

        if row_fill:
            for c in range(1, len(all_headers) + 1):
                ws.cell(row=row_idx, column=c).fill = row_fill

        # 匹配度等级字体
        ml_cell = ws.cell(row=row_idx, column=col_match_level)
        if match_level == '高匹配':
            ml_cell.font = FONT_HIGH
        elif match_level == '低匹配':
            ml_cell.font = FONT_LOW
        elif match_level == '不匹配':
            ml_cell.font = FONT_NONE

        # 置信度字体
        if is_low_conf:
            ws.cell(row=row_idx, column=col_confidence).font = Font(bold=True, color='9C0006', size=12)

        # API状态字体
        if is_fail:
            ws.cell(row=row_idx, column=col_api_status).font = FONT_FAIL

        # 复核标记字体
        if rec.get('是否人工复核') == '是':
            ws.cell(row=row_idx, column=col_manual).font = FONT_REVIEW

    # ---- 列宽 ----
    for col_idx, h in enumerate(all_headers, 1):
        if h in ('判断理由（详细）', '摘要', '权利要求', '第一权利要求'):
            ws.column_dimensions[get_column_letter(col_idx)].width = 40
        elif h in ('匹配产业（十大舰队）',):
            ws.column_dimensions[get_column_letter(col_idx)].width = 24
        elif h in ('命中关键词', '二级目录匹配', '三级目录匹配', '复核原因', 'API原始响应'):
            ws.column_dimensions[get_column_letter(col_idx)].width = 25
        elif h in ('API调用状态',):
            ws.column_dimensions[get_column_letter(col_idx)].width = 14
        elif h in ('匹配度等级', '是否人工复核'):
            ws.column_dimensions[get_column_letter(col_idx)].width = 14
        elif h in ('置信度',):
            ws.column_dimensions[get_column_letter(col_idx)].width = 10
        else:
            ws.column_dimensions[get_column_letter(col_idx)].width = 15

    # ---- 冻结表头 + 自动筛选 ----
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f"A1:{get_column_letter(len(all_headers))}{len(results) + 1}"

    # ---- 图例 Sheet ----
    ws_l = wb.create_sheet("图例说明")
    legend = [
        ["颜色/格式",         "含义",         "说明"],
        ["绿色背景",          "高匹配",       "专利与对应产业高度相关，可直接采用"],
        ["黄色背景",          "低匹配",       "专利与产业有一定关联但不够紧密"],
        ["红色背景",          "不匹配",       "专利与中山十大舰队产业无明显关联，不需复核"],
        ["橙色背景",          "需人工复核",   "置信度<0.5且非不匹配，需人工确认"],
        ["灰色背景",          "API调用失败",  "AI模型调用失败，需人工处理"],
        ["深红色置信度数字",  "置信度低",     "置信度数值低于0.5，可靠性不足"],
        ["红色粗体[是]",      "已标记复核",   "该条记录需要人工复核确认"],
    ]
    fills_legend = [None, FILL_HIGH, FILL_LOW, FILL_NONE, FILL_REVIEW, FILL_FAIL, None, None]
    for r, row_data in enumerate(legend, 1):
        for c, val in enumerate(row_data, 1):
            cell = ws_l.cell(row=r, column=c, value=val)
            if r == 1:
                cell.fill = FILL_HEADER
                cell.font = FONT_HEADER
            elif fills_legend[r-1]:
                cell.fill = fills_legend[r-1]
    ws_l.column_dimensions['A'].width = 28
    ws_l.column_dimensions['B'].width = 20
    ws_l.column_dimensions['C'].width = 55

    wb.save(final_output)

    # ================================================================
    # 统计
    # ================================================================
    success_count = sum(1 for r in results if r.get('API调用状态') == '成功')
    high_count = sum(1 for r in results if r.get('匹配度等级') == '高匹配')
    low_count = sum(1 for r in results if r.get('匹配度等级') == '低匹配')
    no_match_count = sum(1 for r in results if r.get('匹配度等级') == '不匹配')
    review_count = sum(1 for r in results if r.get('是否人工复核') == '是')

    print(f"\n{'=' * 70}")
    print(f"完成！")
    print(f"  API 调用成功: {success_count}/{len(records)}")
    print(f"  高匹配: {high_count} 条")
    print(f"  低匹配: {low_count} 条")
    print(f"  不匹配: {no_match_count} 条")
    print(f"  需人工复核: {review_count} 条")
    print(f"  结果文件: {final_output}")
    print(f"{'=' * 70}")


if __name__ == '__main__':
    main()
