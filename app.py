# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings
import os
import re
import tempfile
import zipfile
from io import BytesIO
import base64

warnings.filterwarnings('ignore')

# 页面配置
st.set_page_config(
    page_title="评论ID匹配工具",
    page_icon="🔗",
    layout="wide"
)

# 初始化session state
if 'processing_complete' not in st.session_state:
    st.session_state.processing_complete = False
if 'result_files' not in st.session_state:
    st.session_state.result_files = {}

# 工具函数
def clean_comment_id(comment_id):
    """清理评论ID，去除各种格式差异"""
    if pd.isna(comment_id) or comment_id is None:
        return ''
    
    comment_id = str(comment_id).strip()
    comment_id = comment_id.replace('\n', '').replace('\r', '').replace('\t', '')
    comment_id = comment_id.strip()
    
    if comment_id.isdigit() or (comment_id.replace('.', '').isdigit() and comment_id.count('.') == 1):
        if '.' in comment_id:
            comment_id = comment_id.split('.')[0]
    
    return comment_id

def normalize_text(text):
    """标准化文本，用于更宽松的匹配"""
    if not text:
        return ''
    
    text = re.sub(r'[\s\u3000]+', '', text)
    text = re.sub(r'[，,。！？；：""''（）【】]', '', text)
    text = text.lower()
    
    return text

def parse_multi_input(input_str):
    """解析多行输入，支持逗号、分号、换行分隔"""
    if not input_str or input_str.strip() == '':
        return []
    
    # 先按换行分割
    lines = input_str.strip().split('\n')
    result = []
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
        
        # 如果一行中有逗号或分号，再分割
        if ',' in line or ';' in line:
            # 替换中文逗号
            line = line.replace('，', ',')
            parts = re.split('[,;]', line)
            for part in parts:
                part = part.strip()
                if part:
                    result.append(part)
        else:
            result.append(line)
    
    # 去重
    return list(dict.fromkeys(result))

def build_mapping_dict(source_files, progress_callback=None):
    """从源文件构建映射字典"""
    comment_to_sentiment = {}
    comment_cleaned_to_sentiment = {}
    comment_normalized_to_sentiment = {}
    
    total_comments = 0
    
    for idx, source_file in enumerate(source_files):
        if progress_callback:
            progress_callback(f"正在处理源文件 {idx+1}/{len(source_files)}: {os.path.basename(source_file['file_path'])}")
        
        try:
            # 读取Excel
            if source_file['sheet_name']:
                df = pd.read_excel(source_file['file_path'], sheet_name=source_file['sheet_name'], dtype=str)
            else:
                df = pd.read_excel(source_file['file_path'], dtype=str)
            
            comment_col = source_file['comment_id_col']
            sentiment_col = source_file['sentiment_col']
            
            if comment_col not in df.columns:
                st.warning(f"文件 {os.path.basename(source_file['file_path'])} 中找不到列 '{comment_col}'，跳过")
                continue
            
            if sentiment_col not in df.columns:
                st.warning(f"文件 {os.path.basename(source_file['file_path'])} 中找不到列 '{sentiment_col}'，跳过")
                continue
            
            for _, row in df.iterrows():
                original_comment = row[comment_col]
                cleaned_comment = clean_comment_id(original_comment)
                normalized_comment = normalize_text(cleaned_comment)
                sentiment = str(row[sentiment_col]).strip() if pd.notna(row[sentiment_col]) else ''
                
                if cleaned_comment and cleaned_comment != 'nan' and len(cleaned_comment) > 0:
                    if original_comment not in comment_to_sentiment:
                        comment_to_sentiment[original_comment] = sentiment
                        total_comments += 1
                    
                    if cleaned_comment not in comment_cleaned_to_sentiment:
                        comment_cleaned_to_sentiment[cleaned_comment] = sentiment
                    
                    if normalized_comment and normalized_comment not in comment_normalized_to_sentiment:
                        comment_normalized_to_sentiment[normalized_comment] = sentiment
        
        except Exception as e:
            st.error(f"读取文件 {os.path.basename(source_file['file_path'])} 失败: {e}")
    
    return {
        'exact': comment_to_sentiment,
        'cleaned': comment_cleaned_to_sentiment,
        'normalized': comment_normalized_to_sentiment,
        'total': total_comments
    }

def process_target_file(target_file_info, mapping_dict, progress_callback=None):
    """处理目标文件"""
    file_path = target_file_info['file_path']
    sheet_names = target_file_info['sheet_names']
    comment_id_col = target_file_info['comment_id_col']
    result_cols = target_file_info['result_cols']
    overwrite = target_file_info.get('overwrite', True)
    
    results = {}
    
    try:
        # 加载工作簿
        wb = load_workbook(file_path, data_only=True)
        
        for sheet_name in sheet_names:
            if progress_callback:
                progress_callback(f"正在处理sheet: {sheet_name}")
            
            if sheet_name not in wb.sheetnames:
                st.warning(f"Sheet '{sheet_name}' 不存在于文件中，跳过")
                continue
            
            ws = wb[sheet_name]
            
            # 获取表头
            headers = []
            for cell in ws[1]:
                header = str(cell.value).strip() if cell.value else ''
                headers.append(header)
            
            # 查找评论ID列
            comment_col_idx = None
            for i, header in enumerate(headers, 1):
                if header == comment_id_col:
                    comment_col_idx = i
                    break
            
            if comment_col_idx is None:
                st.warning(f"Sheet '{sheet_name}' 中找不到评论ID列 '{comment_id_col}'，跳过")
                continue
            
            # 查找或创建结果列
            result_col_indices = {}
            for result_col in result_cols:
                result_col_idx = None
                for i, header in enumerate(headers, 1):
                    if header == result_col:
                        result_col_idx = i
                        break
                
                if result_col_idx is None:
                    result_col_idx = len(headers) + len(result_col_indices) + 1
                    ws.cell(row=1, column=result_col_idx, value=result_col)
                
                result_col_indices[result_col] = result_col_idx
            
            # 统计匹配情况
            match_stats = {
                'exact_match': 0,
                'cleaned_match': 0,
                'normalized_match': 0,
                'no_match': 0,
                'empty': 0,
                'skipped': 0,
                'total_rows': 0
            }
            
            # 处理每一行
            for row_idx in range(2, ws.max_row + 1):
                match_stats['total_rows'] += 1
                
                # 检查是否跳过已有结果
                if not overwrite:
                    all_filled = True
                    for result_col, col_idx in result_col_indices.items():
                        existing_value = ws.cell(row=row_idx, column=col_idx).value
                        if not existing_value or str(existing_value).strip() == '':
                            all_filled = False
                            break
                    if all_filled:
                        match_stats['skipped'] += 1
                        continue
                
                comment_cell = ws.cell(row=row_idx, column=comment_col_idx)
                original_comment = comment_cell.value if comment_cell.value else ''
                
                cleaned_comment = clean_comment_id(original_comment)
                normalized_comment = normalize_text(cleaned_comment)
                
                sentiment_value = ""
                match_type = ""
                
                if cleaned_comment and cleaned_comment != 'nan' and len(cleaned_comment) > 0:
                    # 策略1: 完全匹配
                    if original_comment in mapping_dict['exact']:
                        sentiment_value = mapping_dict['exact'][original_comment]
                        match_type = "exact"
                        match_stats['exact_match'] += 1
                    
                    # 策略2: 清理后匹配
                    elif cleaned_comment in mapping_dict['cleaned']:
                        sentiment_value = mapping_dict['cleaned'][cleaned_comment]
                        match_type = "cleaned"
                        match_stats['cleaned_match'] += 1
                    
                    # 策略3: 标准化匹配
                    elif normalized_comment in mapping_dict['normalized']:
                        sentiment_value = mapping_dict['normalized'][normalized_comment]
                        match_type = "normalized"
                        match_stats['normalized_match'] += 1
                    
                    else:
                        match_stats['no_match'] += 1
                else:
                    match_stats['empty'] += 1
                
                # 写入所有结果列
                for result_col, col_idx in result_col_indices.items():
                    ws.cell(row=row_idx, column=col_idx, value=sentiment_value)
                
                # 进度显示
                if row_idx % 5000 == 0 and progress_callback:
                    progress_callback(f"已处理 {row_idx-1}/{ws.max_row-1} 行")
            
            results[sheet_name] = match_stats
        
        # 保存到内存
        output = BytesIO()
        wb.save(output)
        output.seek(0)
        
        return output, results
    
    except Exception as e:
        st.error(f"处理目标文件失败: {e}")
        return None, None

# ==================== UI界面 ====================

st.title("🔗 评论ID匹配工具")
st.markdown("从源文件匹配评论情感到目标文件，支持多文件、多sheet、多列名配置")

# 侧边栏配置
with st.sidebar:
    st.header("⚙️ 全局配置")
    
    overwrite = st.radio(
        "已有结果处理方式",
        options=[True, False],
        format_func=lambda x: "覆盖已有结果" if x else "只填充空值",
        index=0
    )
    
    st.markdown("---")
    st.markdown("### 匹配策略说明")
    st.markdown("""
    1. **完全匹配**：原始ID完全一致
    2. **清理后匹配**：去除空格、换行符后匹配
    3. **标准化匹配**：去除标点符号、全角空格后匹配
    """)

# 主界面 - 使用Tab布局
tab1, tab2, tab3 = st.tabs(["📂 源文件配置", "🎯 目标文件配置", "🚀 执行匹配"])

# Tab 1: 源文件配置
with tab1:
    st.subheader("源文件配置（匹配数据的来源）")
    st.markdown("配置一个或多个源文件，用于构建评论ID到情感的映射字典")
    
    if 'source_files' not in st.session_state:
        st.session_state.source_files = []
    
    # 添加源文件的表单
    with st.expander("➕ 添加源文件", expanded=len(st.session_state.source_files) == 0):
        col1, col2 = st.columns(2)
        
        with col1:
            source_file_upload = st.file_uploader(
                "上传源文件",
                type=['xlsx', 'xls'],
                key="source_upload",
                help="支持Excel文件(.xlsx, .xls)"
            )
        
        with col2:
            source_sheet_name = st.text_input(
                "Sheet名称（可选）",
                placeholder="留空则使用第一个sheet",
                key="source_sheet",
                help="指定要读取的sheet名称，留空则使用第一个sheet"
            )
        
        col1, col2 = st.columns(2)
        with col1:
            source_comment_col = st.text_input(
                "评论ID列名",
                value="评论ID",
                key="source_comment_col",
                help="源文件中评论ID所在的列名"
            )
        
        with col2:
            source_sentiment_col = st.text_input(
                "情感列名",
                value="修正舆情",
                key="source_sentiment_col",
                help="源文件中情感值所在的列名"
            )
        
        if st.button("添加到源文件列表", key="add_source"):
            if source_file_upload:
                # 保存临时文件
                with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
                    tmp_file.write(source_file_upload.getvalue())
                    tmp_path = tmp_file.name
                
                st.session_state.source_files.append({
                    'file_name': source_file_upload.name,
                    'file_path': tmp_path,
                    'sheet_name': source_sheet_name if source_sheet_name else None,
                    'comment_id_col': source_comment_col,
                    'sentiment_col': source_sentiment_col
                })
                st.success(f"已添加: {source_file_upload.name}")
                st.rerun()
            else:
                st.error("请先上传文件")
    
    # 显示已添加的源文件列表
    if st.session_state.source_files:
        st.markdown("### 已添加的源文件")
        for i, sf in enumerate(st.session_state.source_files):
            col1, col2, col3, col4, col5 = st.columns([3, 2, 2, 2, 1])
            with col1:
                st.write(f"📄 {sf['file_name']}")
            with col2:
                st.write(f"Sheet: {sf['sheet_name'] or '第一个'}")
            with col3:
                st.write(f"ID列: {sf['comment_id_col']}")
            with col4:
                st.write(f"情感列: {sf['sentiment_col']}")
            with col5:
                if st.button("🗑️", key=f"del_source_{i}"):
                    # 删除临时文件
                    if os.path.exists(sf['file_path']):
                        os.unlink(sf['file_path'])
                    st.session_state.source_files.pop(i)
                    st.rerun()
        
        if st.button("清空所有源文件"):
            for sf in st.session_state.source_files:
                if os.path.exists(sf['file_path']):
                    os.unlink(sf['file_path'])
            st.session_state.source_files = []
            st.rerun()
    else:
        st.info("暂无源文件，请点击上方添加")

# Tab 2: 目标文件配置
with tab2:
    st.subheader("目标文件配置（需要匹配的文件）")
    
    if 'target_config' not in st.session_state:
        st.session_state.target_config = {}
    
    col1, col2 = st.columns(2)
    
    with col1:
        target_file_upload = st.file_uploader(
            "上传目标文件",
            type=['xlsx', 'xls'],
            key="target_upload",
            help="需要匹配评论情感的文件"
        )
    
    with col2:
        target_comment_col = st.text_input(
            "目标文件评论ID列名",
            value="评论ID",
            key="target_comment_col",
            help="目标文件中评论ID所在的列名"
        )
    
    # 结果列名（支持多个）
    st.markdown("### 结果列名配置")
    st.markdown("支持多个结果列，每行一个或用逗号分隔")
    
    result_cols_input = st.text_area(
        "要写入的结果列名",
        value="修正舆情\n舆情",
        height=100,
        key="result_cols",
        help="每行一个列名，或用逗号分隔。会创建多个列并写入相同的匹配结果"
    )
    
    # Sheet名称配置（支持多个）
    st.markdown("### 要处理的Sheet")
    st.markdown("支持多个sheet，每行一个或用逗号分隔")
    
    target_sheets_input = st.text_area(
        "Sheet名称列表",
        value="50万\n100万",
        height=100,
        key="target_sheets",
        help="每行一个sheet名，或用逗号分隔。只会处理这些sheet"
    )
    
    if target_file_upload:
        # 保存临时文件
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
            tmp_file.write(target_file_upload.getvalue())
            target_temp_path = tmp_file.name
        
        st.session_state.target_config = {
            'file_name': target_file_upload.name,
            'file_path': target_temp_path,
            'comment_id_col': target_comment_col,
            'result_cols': parse_multi_input(result_cols_input),
            'sheet_names': parse_multi_input(target_sheets_input),
            'overwrite': overwrite
        }
        
        st.success(f"目标文件已配置: {target_file_upload.name}")
        
        # 显示配置信息
        st.markdown("### 当前配置")
        st.write(f"- 评论ID列: `{target_comment_col}`")
        st.write(f"- 结果列: {st.session_state.target_config['result_cols']}")
        st.write(f"- 要处理的Sheet: {st.session_state.target_config['sheet_names']}")
    else:
        st.info("请上传目标文件")

# Tab 3: 执行匹配
with tab3:
    st.subheader("执行匹配")
    
    # 检查配置完整性
    config_ok = True
    
    if not st.session_state.source_files:
        st.warning("⚠️ 请先在「源文件配置」中添加至少一个源文件")
        config_ok = False
    
    if not st.session_state.target_config:
        st.warning("⚠️ 请先在「目标文件配置」中上传目标文件")
        config_ok = False
    
    if st.session_state.target_config:
        if not st.session_state.target_config.get('result_cols'):
            st.warning("⚠️ 请配置结果列名")
            config_ok = False
        if not st.session_state.target_config.get('sheet_names'):
            st.warning("⚠️ 请配置要处理的Sheet名称")
            config_ok = False
    
    if config_ok:
        st.info(f"""
        ### 准备就绪
        
        - **源文件数量**: {len(st.session_state.source_files)} 个
        - **目标文件**: {st.session_state.target_config['file_name']}
        - **要处理的Sheet**: {', '.join(st.session_state.target_config['sheet_names'])}
        - **结果列**: {', '.join(st.session_state.target_config['result_cols'])}
        - **处理方式**: {'覆盖已有结果' if st.session_state.target_config['overwrite'] else '只填充空值'}
        """)
        
        if st.button("🚀 开始匹配", type="primary"):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            try:
                # 第一步：构建映射字典
                status_text.text("正在构建评论ID映射字典...")
                progress_bar.progress(10)
                
                mapping_dict = build_mapping_dict(
                    st.session_state.source_files,
                    lambda msg: status_text.text(msg)
                )
                
                progress_bar.progress(40)
                status_text.text(f"映射字典构建完成，共 {mapping_dict['total']} 条唯一评论")
                
                # 第二步：处理目标文件
                status_text.text("正在处理目标文件...")
                progress_bar.progress(50)
                
                output_file, results = process_target_file(
                    st.session_state.target_config,
                    mapping_dict,
                    lambda msg: status_text.text(msg)
                )
                
                if output_file:
                    progress_bar.progress(90)
                    
                    # 显示统计结果
                    st.success("✅ 匹配完成！")
                    
                    st.markdown("### 匹配统计")
                    for sheet_name, stats in results.items():
                        st.markdown(f"**Sheet: {sheet_name}**")
                        col1, col2, col3, col4, col5, col6 = st.columns(6)
                        with col1:
                            st.metric("总行数", stats['total_rows'])
                        with col2:
                            st.metric("完全匹配", stats['exact_match'])
                        with col3:
                            st.metric("清理匹配", stats['cleaned_match'])
                        with col4:
                            st.metric("标准化匹配", stats['normalized_match'])
                        with col5:
                            st.metric("未匹配", stats['no_match'])
                        with col6:
                            total_matched = stats['exact_match'] + stats['cleaned_match'] + stats['normalized_match']
                            match_rate = (total_matched / (total_matched + stats['no_match']) * 100) if (total_matched + stats['no_match']) > 0 else 0
                            st.metric("匹配率", f"{match_rate:.1f}%")
                    
                    progress_bar.progress(100)
                    status_text.text("处理完成！")
                    
                    # 下载按钮
                    st.markdown("### 📥 下载结果")
                    
                    b64 = base64.b64encode(output_file.getvalue()).decode()
                    file_name = st.session_state.target_config['file_name'].replace('.xlsx', '_已匹配.xlsx')
                    download_link = f'<a href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}" download="{file_name}" style="display: inline-block; background-color: #ff4b4b; color: white; padding: 10px 20px; text-align: center; text-decoration: none; border-radius: 5px;">📊 下载匹配结果</a>'
                    st.markdown(download_link, unsafe_allow_html=True)
                    
                    st.session_state.processing_complete = True
                    
                else:
                    st.error("处理失败，请检查配置")
                    
            except Exception as e:
                st.error(f"处理失败: {str(e)}")
                import traceback
                st.code(traceback.format_exc())
            
            finally:
                # 清理临时文件
                for sf in st.session_state.source_files:
                    if os.path.exists(sf['file_path']):
                        try:
                            os.unlink(sf['file_path'])
                        except:
                            pass
                if st.session_state.target_config and os.path.exists(st.session_state.target_config['file_path']):
                    try:
                        os.unlink(st.session_state.target_config['file_path'])
                    except:
                        pass
    else:
        st.info("请完成所有配置后开始匹配")

# 页脚
st.markdown("---")
st.markdown("💡 **使用说明**")
st.markdown("""
1. 在「源文件配置」中添加一个或多个源文件（用于构建评论ID到情感的映射）
2. 在「目标文件配置」中上传需要匹配的目标文件，配置列名和Sheet
3. 在「执行匹配」中点击开始匹配
4. 下载匹配后的文件
""")