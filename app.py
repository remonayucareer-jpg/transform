# -*- coding: utf-8 -*-
"""
信息采集表解析工具 - Streamlit 版本
将信息采集表和知识库文件中的咨询信息，合并导出为一个 TXT 文档。
"""
import io
import streamlit as st
import openpyxl

# ============================================================
# 页面配置
# ============================================================
st.set_page_config(
    page_title="信息采集表解析工具 - 咨询信息导出",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ============================================================
# 自定义 CSS（还原原 HTML 页面设计）
# ============================================================
st.markdown("""
<style>
    /* 渐变背景 */
    .stApp {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        min-height: 100vh;
    }

    /* 隐藏 Streamlit 默认头部 */
    #MainMenu, footer, header {
        visibility: hidden;
    }

    /* 白色容器卡片 */
    .main .block-container {
        max-width: 900px;
        padding-top: 40px;
        padding-bottom: 40px;
    }

    .tool-container {
        background: #fff;
        border-radius: 16px;
        box-shadow: 0 20px 60px rgba(0,0,0,0.3);
        padding: 40px;
    }

    /* 标题 */
    .tool-title {
        text-align: center;
        color: #333;
        margin-bottom: 8px;
        font-size: 26px;
        font-weight: 600;
    }
    .tool-subtitle {
        text-align: center;
        color: #888;
        margin-bottom: 30px;
        font-size: 14px;
    }

    /* 上传卡片 */
    .upload-card {
        background: #fafafa;
        border: 1px solid #e0e0e0;
        border-radius: 12px;
        padding: 16px;
        height: 100%;
    }
    .upload-card h3 {
        font-size: 15px;
        color: #333;
        margin-bottom: 12px;
        text-align: center;
    }
    .card-icon {
        font-size: 16px;
    }
    .card-icon.pink {
        color: #ff6b9d;
    }


    /* 文件上传控件样式（还原原 HTML 虚线拖拽框） */
    .stFileUploader {
        margin-top: -10px;
    }
    .stFileUploader > div > div {
        border: 2px dashed #ccc !important;
        border-radius: 12px !important;
        background: #fafafa !important;
        padding: 24px 16px !important;
        transition: all 0.3s;
    }
    .stFileUploader > div > div:hover {
        border-color: #667eea !important;
        background: #f0f2ff !important;
    }
    .stFileUploader [data-testid="stFileUploaderDropzone"] {
        border: none !important;
        background: transparent !important;
        padding: 0 !important;
    }
    .stFileUploader [data-testid="stFileUploaderDropzone"] div {
        color: #666 !important;
        font-size: 15px !important;
    }
    /* 黄色文件夹图标 */
    .stFileUploader [data-testid="stFileUploaderDropzone"]::before {
        content: "📁";
        font-size: 48px;
        display: block;
        margin-bottom: 12px;
        text-align: center;
    }
    /* 隐藏"浏览文件"按钮文字，保持简洁 */
    .stFileUploader [data-testid="stFileUploaderDropzone"] button {
        display: none !important;
    }

    /* 导出按钮（长椭圆形浅紫色） */
    .stButton > button {
        background: #8b7cf6 !important;
        color: #fff !important;
        border: none !important;
        border-radius: 999px !important;
        padding: 14px 40px !important;
        font-size: 16px !important;
        font-weight: 500 !important;
        width: 100%;
        transition: all 0.3s;
    }
    .stButton > button:hover {
        background: #7a6ae8 !important;
    }

    /* 下载按钮 */
    .stDownloadButton > button {
        background: #8b7cf6 !important;
        color: #fff !important;
        border: none !important;
        border-radius: 999px !important;
        padding: 14px 40px !important;
        font-size: 16px !important;
        font-weight: 500 !important;
        width: 100%;
    }
    .stDownloadButton > button:hover {
        background: #7a6ae8 !important;
    }


    /* 预览区域 */
    .preview-title {
        font-size: 18px;
        color: #333;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 8px;
    }
    .preview-title .count {
        background: #667eea;
        color: #fff;
        border-radius: 20px;
        padding: 2px 12px;
        font-size: 13px;
    }
    .stTextArea textarea {
        background: #f8f8f8 !important;
        border: 1px solid #e0e0e0 !important;
        border-radius: 8px !important;
        font-family: "Consolas", "Courier New", monospace !important;
        font-size: 13px !important;
        line-height: 1.6 !important;
        color: #333 !important;
    }

    /* 规则说明（灰色微背景 + 蓝色竖向装饰线） */
    .rules {
        margin-top: 30px;
        padding: 16px;
        background: #f5f5f5;
        border-radius: 8px;
        border-left: 4px solid #4a7dff;
    }
    .rules h3 {
        font-size: 15px;
        color: #333;
        margin-bottom: 8px;
    }
    .rules ul {
        padding-left: 20px;
        color: #333;
        font-size: 13px;
        line-height: 1.8;
    }
    .rules li {
        margin-bottom: 4px;
    }
    .rules .gray {
        color: #c62828;
        font-weight: bold;
    }
    .rules .yellow {
        color: #b8860b;
        font-weight: bold;
    }


    /* 成功/错误提示 */
    .stAlert {
        border-radius: 8px !important;
    }
</style>
""", unsafe_allow_html=True)


# ============================================================
# 工具函数
# ============================================================
def is_hotel_filled(cell):
    """
    判断 H 列单元格是否为黄色（酒店已填写）。
    黄色（rgb=FFFFF2CC）→ 已填写，选中；灰色（theme=0）→ 未填写，排除。
    """
    if cell is None:
        return True  # 无单元格，默认包含
    fill = cell.fill
    if fill is None or fill.patternType is None:
        return True  # 无填充样式，默认包含
    fg = fill.fgColor
    if fg is None:
        return True
    # 检查 rgb 是否为有效颜色（黄色 FFFFF2CC = 已填写）
    try:
        rgb = fg.rgb
        if rgb and isinstance(rgb, str) and len(rgb) >= 6:
            return True  # 有有效 rgb 颜色 → 已填写（黄色）
    except Exception:
        pass
    # 灰色：使用 theme 颜色（theme=0）→ 未填写
    return False


def extract_all_info(wb):
    """
    提取「咨询信息」sheet 的全部咨询信息。
    返回 rows 列表，每个元素包含 level1/level2/level3/answer。
    """
    if '咨询信息' not in wb.sheetnames:
        raise ValueError(f"未找到「咨询信息」sheet，当前sheet列表：{', '.join(wb.sheetnames)}")

    ws = wb['咨询信息']
    result = []

    for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row), start=1):
        # B列(索引1) = 一级信息点
        level1 = str(row[1].value).strip() if len(row) > 1 and row[1].value else ''
        # 跳过表头行（一级信息点为"一级信息点"）
        if not level1 or level1 == '一级信息点':
            continue

        # E列(索引4) = 问法（示例）
        # F列(索引5) = 酒店填写
        questions_raw = str(row[4].value).strip() if len(row) > 4 and row[4].value else ''
        answer = str(row[5].value).strip() if len(row) > 5 and row[5].value else ''

        if not questions_raw:
            continue

        # 检查 H 列填充色：黄色=酒店已填写(选中)，灰色=未填写(排除)
        h_cell = row[7] if len(row) > 7 else None
        if not is_hotel_filled(h_cell):
            continue

        result.append({
            'level1': level1,                          # B列 一级信息点
            'level2': str(row[2].value).strip() if len(row) > 2 and row[2].value else '',  # C列 二级信息点
            'level3': str(row[3].value).strip() if len(row) > 3 and row[3].value else '',  # D列 三级信息点
            'answer': answer,                          # F列 酒店填写
        })

    return result


def build_txt(rows):
    """
    构建咨询信息 txt：按一级信息点分章节，每个一级信息点下再按二级信息点编号。
    """
    lines = []
    lines.append('咨询信息（信息采集表）')
    lines.append('=' * 40)
    lines.append('')

    # 按 level1（一级信息点）分组，保持原始顺序
    level1_groups = []
    level1_map = {}
    for item in rows:
        if item['level1'] not in level1_map:
            level1_map[item['level1']] = []
            level1_groups.append(item['level1'])
        level1_map[item['level1']].append(item)

    # 全局连续编号（跨所有一级信息点）
    global_idx = 0

    # 每个一级信息点作为一个章节
    for level1_name in level1_groups:
        items = level1_map[level1_name]

        # 章节标题
        lines.append(level1_name)
        lines.append('=' * 40)
        lines.append('')

        # 在该一级信息点下，按 level2（二级信息点）分组
        level2_groups = []
        level2_map = {}
        for item in items:
            if item['level2'] not in level2_map:
                level2_map[item['level2']] = []
                level2_groups.append(item['level2'])
            level2_map[item['level2']].append(item)

        # 每个二级信息点编号（全局连续）
        for group_name in level2_groups:
            sub_items = level2_map[group_name]
            global_idx += 1
            lines.append(f"{global_idx}. {group_name}")
            for item in sub_items:
                lines.append(f"   {item['level3']}")
                lines.append('   回复：')
                # 回复内容可能有多行，逐行缩进
                for a_line in item['answer'].split('\n'):
                    lines.append('     ' + a_line)
                lines.append('')
            lines.append('')

        lines.append('')

    return '\n'.join(lines)


def extract_knowledge(wb):
    """
    提取知识库文件的 D列（问题）与 E列（回复）。
    """
    if not wb.sheetnames:
        raise ValueError('文件中没有sheet')

    sheet_name = wb.sheetnames[0]  # 取第一个sheet
    ws = wb[sheet_name]
    result = []

    for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
        # D列(索引3) = 分支名称（问题）
        # E列(索引4) = 回复答案
        question = str(row[3].value).strip() if len(row) > 3 and row[3].value else ''
        answer = str(row[4].value).strip() if len(row) > 4 and row[4].value else ''

        # 跳过空行（D和E都为空）
        if not question and not answer:
            continue

        result.append({
            'question': question,
            'answer': answer,
        })

    return result


def build_knowledge_txt(rows):
    """
    构建知识库问答 txt：带编号的问答对。
    """
    lines = []
    lines.append('知识库问答')
    lines.append('=' * 40)
    lines.append('')

    for idx, item in enumerate(rows, start=1):
        lines.append(f"{idx}. {item['question']}")
        lines.append('   回复：')
        # 回复内容可能有多行，逐行缩进
        for a_line in item['answer'].split('\n'):
            lines.append('     ' + a_line)
        lines.append('')

    return '\n'.join(lines)


# ============================================================
# 页面主体（还原原 HTML 设计）
# ============================================================
st.markdown('<div class="tool-container">', unsafe_allow_html=True)

# 标题
st.markdown('<h1 class="tool-title">📋 信息采集表解析工具</h1>', unsafe_allow_html=True)
st.markdown('<p class="tool-subtitle">上传两个文件，自动合并导出为一个 TXT 文档</p>', unsafe_allow_html=True)

# 两个上传卡片（并排）
col1, col2 = st.columns(2)

with col1:
    st.markdown("""
    <div class="upload-card">
        <h3><span class="card-icon">📄</span> 信息采集表</h3>
    </div>
    """, unsafe_allow_html=True)
    info_file = st.file_uploader(
        "点击选择文件，或将文件拖拽到此处\n支持 .xlsx 格式的信息采集表",
        type=["xlsx", "xls"],
        key="info_uploader",
        label_visibility="collapsed",
    )

with col2:
    st.markdown("""
    <div class="upload-card">
        <h3><span class="card-icon pink">🧠</span> 知识库文件</h3>
    </div>
    """, unsafe_allow_html=True)
    knowledge_file = st.file_uploader(
        "点击选择文件，或将文件拖拽到此处\n支持 .xlsx 格式的知识库文件（如 export-knowledge.xlsx）",
        type=["xlsx", "xls"],
        key="knowledge_uploader",
        label_visibility="collapsed",
    )


# 显示各自的问题数量
info_count = None
knowledge_count = None
info_wb = None
knowledge_wb = None

if info_file is not None:
    try:
        info_wb = openpyxl.load_workbook(io.BytesIO(info_file.getvalue()), data_only=False)
        info_rows = extract_all_info(info_wb)
        info_count = len(info_rows)
        st.success(f"✅ 已选择文件：{info_file.name}（共 {len(info_wb.sheetnames)} 个sheet，咨询问题 {info_count} 个）")
    except Exception as e:
        st.error(f"❌ 文件解析失败：{e}")

if knowledge_file is not None:
    try:
        knowledge_wb = openpyxl.load_workbook(io.BytesIO(knowledge_file.getvalue()), data_only=False)
        knowledge_rows = extract_knowledge(knowledge_wb)
        knowledge_count = len(knowledge_rows)
        st.success(f"✅ 已选择文件：{knowledge_file.name}（共 {len(knowledge_wb.sheetnames)} 个sheet，问答 {knowledge_count} 条）")
    except Exception as e:
        st.error(f"❌ 文件解析失败：{e}")

# 导出按钮
st.markdown("<br>", unsafe_allow_html=True)
export_ready = info_file is not None and knowledge_file is not None

if export_ready:
    if st.button("🚀 合并导出 TXT", type="primary", use_container_width=True):
        try:
            # 1. 信息采集表
            info_rows = extract_all_info(info_wb)
            if len(info_rows) == 0:
                st.error("未找到咨询信息数据，请检查信息采集表格式")
            else:
                info_txt = build_txt(info_rows)

                # 2. 知识库文件
                knowledge_rows = extract_knowledge(knowledge_wb)
                if len(knowledge_rows) == 0:
                    st.error("未找到问答数据，请检查知识库文件格式")
                else:
                    knowledge_txt = build_knowledge_txt(knowledge_rows)

                    # 3. 合并为一个txt
                    combined = info_txt + '\n\n\n' + knowledge_txt

                    # 显示预览标题（带数量徽章）
                    total = len(info_rows) + len(knowledge_rows)
                    st.markdown(f'<div class="preview-title">📄 导出预览 <span class="count">{total} 条</span></div>', unsafe_allow_html=True)

                    # 预览内容
                    st.text_area(
                        "预览内容",
                        value=combined,
                        height=400,
                        disabled=True,
                        label_visibility="collapsed",
                    )

                    # 下载按钮
                    base_name = info_file.name.rsplit('.', 1)[0]
                    st.download_button(
                        label="⬇️ 下载 TXT 文件",
                        data=combined.encode('utf-8-sig'),
                        file_name=f"{base_name}_合并导出.txt",
                        mime="text/plain",
                        type="primary",
                        use_container_width=True,
                    )

                    st.success(f"导出成功！咨询信息 {len(info_rows)} 条 + 知识库问答 {len(knowledge_rows)} 条")
        except Exception as e:
            st.error(f"导出失败：{e}")
else:
    st.info("请先上传两个文件，然后点击「合并导出 TXT」")

# 规则说明
st.markdown("""
<div class="rules">
    <h3>📌 导出规则</h3>
    <ul>
        <li><b>信息采集表</b>：读取「咨询信息」sheet 的全部数据行（餐饮、客房设施、休闲设施、其他设施服务、周边信息、酒店政策），按一级信息点（B列）分章节，再按二级信息点（C列）分组并连续编号，展示三级信息点（D列）与酒店回复（F列）</li>
        <li><b>信息采集表筛选</b>：检查 H 列填充色，<span class="gray">灰色</span>（酒店未填写）→ 排除；<span class="yellow">黄色</span>（酒店已填写）→ 选中</li>
        <li><b>知识库文件</b>：读取第一个 sheet，提取 D 列（分支名称）作为问题、E 列（回复答案）作为回复，跳过表头行和空行，逐条生成带编号的问答对</li>
        <li>两个文件的内容合并到同一个 TXT 文档中，先输出「咨询信息」，再输出「知识库问答」</li>
    </ul>
</div>
""", unsafe_allow_html=True)

st.markdown('</div>', unsafe_allow_html=True)
