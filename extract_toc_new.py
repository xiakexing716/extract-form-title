# -*- coding: utf-8 -*-
"""
Streamlit应用：Word文档TFL目录和脚注提取工具（纯python-docx版本）
无需安装Microsoft Word
"""

import streamlit as st
import os
import tempfile
import re
from datetime import datetime
import numpy as np
import pandas as pd
from docx import Document
from docx.oxml import parse_xml
import zipfile
import xml.etree.ElementTree as ET

# 设置页面配置
st.set_page_config(
    page_title="Word TFL提取工具",
    page_icon="📄",
    layout="wide"
)


def clean_sheet_name(name):
    """清理Excel工作表名称，移除非法字符"""
    illegal_chars = r'[\[\]\/\\*\?:]'
    name = re.sub(illegal_chars, '', name)
    if name.startswith("'"):
        name = name[1:]
    if len(name) > 31:
        name = name[:31]
    if not name:
        name = "Sheet1"
    return name


def get_outline_level_from_docx(docx_path):
    """
    从.docx文件中提取大纲级别信息
    注意：.doc文件不支持，需要先转换为.docx
    """
    try:
        # 读取docx文件（实际上是一个zip文件）
        with zipfile.ZipFile(docx_path, 'r') as zip_ref:
            # 读取document.xml
            xml_content = zip_ref.read('word/document.xml')

        # 解析XML
        root = ET.fromstring(xml_content)

        # 定义命名空间
        namespaces = {
            'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        }

        # 查找所有段落
        paragraphs = root.findall('.//w:p', namespaces)

        results = []
        for p in paragraphs:
            # 检查是否有大纲级别
            pPr = p.find('.//w:pPr', namespaces)
            if pPr is not None:
                outlineLvl = pPr.find('.//w:outlineLvl', namespaces)
                if outlineLvl is not None:
                    level = int(
                        outlineLvl.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val', '0'))
                    # 获取段落文本
                    text_elements = p.findall('.//w:t', namespaces)
                    text = ''.join([t.text for t in text_elements if t.text])
                    if text.strip():
                        results.append({
                            'level': level + 1,  # 转换为1-based
                            'text': text.strip()
                        })

        return results

    except Exception as e:
        st.error(f"解析docx文件失败: {str(e)}")
        return None


def extract_toc3_from_docx(infile, outlinelv=2):
    """
    从Word文档（.docx）中提取指定大纲级别的目录信息
    纯python-docx实现，不需要Word
    """
    try:
        # 检查文件扩展名
        if infile.lower().endswith('.doc'):
            st.error("❌ 不支持.doc格式，请转换为.docx格式")
            return None

        # 使用python-docx读取
        doc = Document(infile)

        types = []
        tabno = []
        title = []

        # 遍历段落
        for p in doc.paragraphs:
            # 检查大纲级别
            if p.style.name and 'Heading' in p.style.name:
                # 从样式名称中提取级别
                try:
                    level = int(p.style.name.replace('Heading', '').strip())
                    if level == outlinelv:
                        text = p.text.strip()
                        if text:
                            types.append("Table")
                            tabno.append("")
                            title.append(text)
                except:
                    pass

            # 备选：检查段落的大纲级别属性
            try:
                if hasattr(p, '_element'):
                    pPr = p._element.find('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr')
                    if pPr is not None:
                        outlineLvl = pPr.find(
                            './/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}outlineLvl')
                        if outlineLvl is not None:
                            level = int(
                                outlineLvl.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val',
                                               '0')) + 1
                            if level == outlinelv:
                                text = p.text.strip()
                                if text:
                                    types.append("Table")
                                    tabno.append("")
                                    title.append(text)
            except:
                pass

        # 如果没找到标题，尝试使用备用方法
        if not title:
            st.warning("未找到指定大纲级别的标题，尝试使用替代方法...")
            # 使用正则匹配数字编号的标题
            for p in doc.paragraphs:
                text = p.text.strip()
                if text and re.match(r'^\d+\.\s+\S', text):
                    types.append("Table")
                    tabno.append("")
                    title.append(text)

        if not title:
            st.warning("未找到任何标题，请检查文档格式")
            # 返回空DataFrame
            rst = pd.DataFrame({
                "Output Type": [],
                "Output Number": [],
                "Title": []
            })
        else:
            # 创建DataFrame
            rst = pd.DataFrame({
                "Output Type": types,
                "Output Number": tabno,
                "Title": title
            })

        # 添加其他列
        for col in ['Required', 'TFL Category', 'Footnote', 'Repeated', 'TxtName', 'RTFName',
                    'Programmer', 'Output Date', 'Status', 'QC Programmer', 'QC Program Name',
                    'QC Completion Date', 'QC Status', 'Comments/Resolutions']:
            rst[col] = np.nan

        col_order = ['Required', 'Output Type', 'TFL Category', 'Output Number', 'Title',
                     'Footnote', 'Repeated', 'TxtName', 'RTFName', 'Programmer', 'Output Date',
                     'Status', 'QC Programmer', 'QC Program Name', 'QC Completion Date',
                     'QC Status', 'Comments/Resolutions']
        rst2 = rst[col_order]

        # 保存Excel
        path = os.path.dirname(infile)
        datestr = datetime.today().strftime('%Y%m%d')
        output_file = os.path.join(path, f"Lots_Draft_{datestr}.xlsx")

        sheet_name = clean_sheet_name('TFLs')

        try:
            with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                rst2.to_excel(writer, index=False, sheet_name=sheet_name)
        except:
            rst2.to_excel(output_file, index=False, sheet_name=sheet_name)

        return output_file

    except Exception as e:
        st.error(f"提取目录时出错: {str(e)}")
        import traceback
        st.error(f"详细错误: {traceback.format_exc()}")
        return None


def get_footnotes_after_table2_from_docx(infile, inlot):
    """
    从Word文档中提取表格后的脚注信息
    纯python-docx实现
    """
    try:
        # 检查文件扩展名
        if infile.lower().endswith('.doc'):
            st.error("❌ 不支持.doc格式，请转换为.docx格式")
            return None

        # 读取现有的LOT文件
        lot = pd.read_excel(inlot, sheet_name=0)

        # 查找标题列
        title_col = None
        possible_title_cols = ['Title', '标题', 'title', 'TITLE']
        for col in possible_title_cols:
            if col in lot.columns:
                title_col = col
                break

        if title_col is None:
            st.error("Excel文件中找不到'Title'列")
            return None

        titles = lot[title_col].to_list()

        # 读取Word文档
        doc = Document(infile)
        paras = doc.paragraphs
        texts = [p.text.strip() for p in paras]

        # 查找每个标题在文档中的位置
        i_res = []
        for i_title in titles:
            clean_title = i_title.replace('\r', '').replace('\n', '').replace('\t', '').strip()
            found = False
            for idx, text in enumerate(texts):
                clean_text = text.replace('\r', '').replace('\n', '').replace('\t', '').strip()
                if clean_text == clean_title:
                    i_res.append(idx)
                    found = True
                    break
            if not found:
                st.warning(f"标题 '{i_title}' 在文档中未找到")
                i_res.append(-1)

        # 提取脚注
        footnotes = []
        for j in range(len(i_res) - 1):
            if i_res[j] != -1 and i_res[j + 1] != -1:
                list_foot = texts[(i_res[j] + 1):(i_res[j + 1])]
                list_foot = [f for f in list_foot if f.strip()]
                footnotes.append('\n'.join(list_foot))
            else:
                footnotes.append("")

        if i_res and i_res[-1] != -1:
            last_foot = texts[(i_res[-1] + 1):]
            last_foot = [f for f in last_foot if f.strip()]
            footnotes.append('\n'.join(last_foot))
        else:
            footnotes.append("")

        # 更新脚注列
        if 'Footnote' not in lot.columns:
            lot['Footnote'] = ""

        if len(footnotes) == len(lot):
            lot['Footnote'] = footnotes
        else:
            if len(footnotes) > len(lot):
                lot['Footnote'] = footnotes[:len(lot)]
            else:
                lot['Footnote'] = footnotes + [""] * (len(lot) - len(footnotes))

        # 保存更新后的Excel
        path = os.path.dirname(infile)
        datestr = datetime.today().strftime('%Y%m%d')
        output_file = os.path.join(path, f"Lots_Draft_footnotes_{datestr}.xlsx")

        sheet_name = clean_sheet_name('TFLs')

        try:
            with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                lot.to_excel(writer, index=False, sheet_name=sheet_name)
        except:
            lot.to_excel(output_file, index=False, sheet_name=sheet_name)

        return output_file

    except Exception as e:
        st.error(f"提取脚注时出错: {str(e)}")
        import traceback
        st.error(f"详细错误: {traceback.format_exc()}")
        return None


def main():
    st.title("📄 Word文档TFL目录和脚注提取工具")
    st.markdown("---")

    # 侧边栏说明
    with st.sidebar:
        st.header("📖 使用说明")
        st.markdown("""
        ### 功能说明
        1. **提取目录**：从Word文档中提取指定大纲级别的标题，生成Excel模板
        2. **提取脚注**：将每个标题后的脚注内容填入Excel模板

        ### 使用步骤
        1. 上传Word文档（**仅支持.docx格式**）
        2. 设置大纲级别（默认为2级）
        3. 点击"提取目录"生成Excel模板
        4. 如需提取脚注，点击"提取脚注"

        ### ⚠️ 重要提示
        - **仅支持 .docx 格式**（不支持 .doc）
        - **不需要安装 Microsoft Word**
        - 如果文档是 .doc 格式，请先转换为 .docx
        - 标题需要使用"标题1"、"标题2"等样式

        ### 支持的标题样式
        - 标题1 (Heading 1)
        - 标题2 (Heading 2)
        - 标题3 (Heading 3)
        - ...
        """)

        st.markdown("---")
        st.caption(f"当前时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

    # 主界面
    col1, col2 = st.columns([2, 1])

    with col1:
        uploaded_file = st.file_uploader(
            "📤 上传Word文档",
            type=['docx'],  # 只允许docx
            help="仅支持.docx格式的Word文档"
        )

        outline_level = st.number_input(
            "📌 大纲级别",
            min_value=1,
            max_value=9,
            value=2,
            step=1,
            help="设置要提取的标题大纲级别（1级=标题1，2级=标题2...）"
        )

    with col2:
        st.write("")
        st.write("")
        extract_btn = st.button(
            "📋 提取目录",
            type="primary",
            use_container_width=True,
            disabled=uploaded_file is None
        )

        footnote_btn = st.button(
            "📝 提取脚注",
            type="secondary",
            use_container_width=True,
            disabled=uploaded_file is None
        )

    if uploaded_file is not None:
        st.success(f"✅ 已上传文件: {uploaded_file.name}")
        st.info(f"📏 文件大小: {uploaded_file.size / 1024:.2f} KB")

        # 检查文件格式
        if uploaded_file.name.lower().endswith('.doc'):
            st.error("❌ 检测到 .doc 格式，请先转换为 .docx 格式再上传！")
            st.info("💡 转换方法：用Word打开文件，选择'文件'→'另存为'，选择'.docx'格式保存")

    st.markdown("---")

    # 处理提取目录
    if extract_btn and uploaded_file is not None:
        if uploaded_file.name.lower().endswith('.doc'):
            st.error("❌ 不支持 .doc 格式，请转换为 .docx 后重试")
        else:
            with st.spinner("正在提取目录，请稍候..."):
                try:
                    with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp_file:
                        tmp_file.write(uploaded_file.getvalue())
                        temp_path = tmp_file.name

                    output_file = extract_toc3_from_docx(temp_path, outline_level)

                    if output_file and os.path.exists(output_file):
                        st.success("✅ 目录提取成功！")

                        try:
                            df = pd.read_excel(output_file, sheet_name=0)
                            st.subheader("📊 提取结果预览")
                            st.dataframe(df.head(10), use_container_width=True)
                            st.caption(f"共提取 {len(df)} 条记录")
                        except Exception as e:
                            st.warning(f"无法预览数据: {str(e)}")

                        with open(output_file, 'rb') as f:
                            data = f.read()
                        st.download_button(
                            label="📥 下载Excel文件",
                            data=data,
                            file_name=os.path.basename(output_file),
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

                        st.session_state['lot_file'] = output_file
                        st.session_state['word_file'] = temp_path
                    else:
                        st.error("❌ 提取失败，请检查文档是否包含标题样式")

                except Exception as e:
                    st.error(f"❌ 处理出错: {str(e)}")
                    import traceback
                    st.error(f"详细错误: {traceback.format_exc()}")

    # 处理提取脚注
    if footnote_btn and uploaded_file is not None:
        if uploaded_file.name.lower().endswith('.doc'):
            st.error("❌ 不支持 .doc 格式，请转换为 .docx 后重试")
        elif 'lot_file' not in st.session_state:
            st.warning("⚠️ 请先提取目录生成Excel文件")
        else:
            with st.spinner("正在提取脚注，请稍候..."):
                try:
                    if 'word_file' not in st.session_state:
                        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp_file:
                            tmp_file.write(uploaded_file.getvalue())
                            st.session_state['word_file'] = tmp_file.name

                    output_file = get_footnotes_after_table2_from_docx(
                        st.session_state['word_file'],
                        st.session_state['lot_file']
                    )

                    if output_file and os.path.exists(output_file):
                        st.success("✅ 脚注提取成功！")

                        try:
                            df = pd.read_excel(output_file, sheet_name=0)
                            st.subheader("📊 提取结果预览（含脚注）")
                            st.dataframe(df.head(10), use_container_width=True)
                            st.caption(f"共 {len(df)} 条记录")
                        except Exception as e:
                            st.warning(f"无法预览数据: {str(e)}")

                        with open(output_file, 'rb') as f:
                            data = f.read()
                        st.download_button(
                            label="📥 下载带脚注的Excel文件",
                            data=data,
                            file_name=os.path.basename(output_file),
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )

                        st.session_state['lot_file'] = output_file
                    else:
                        st.error("❌ 脚注提取失败")

                except Exception as e:
                    st.error(f"❌ 处理出错: {str(e)}")
                    import traceback
                    st.error(f"详细错误: {traceback.format_exc()}")

    # 清理临时文件
    if st.button("🧹 清理临时文件"):
        try:
            if 'lot_file' in st.session_state:
                if os.path.exists(st.session_state['lot_file']):
                    os.remove(st.session_state['lot_file'])
            if 'word_file' in st.session_state:
                if os.path.exists(st.session_state['word_file']):
                    os.remove(st.session_state['word_file'])
            st.session_state.clear()
            st.success("✅ 临时文件已清理")
        except Exception as e:
            st.warning(f"清理时出错: {str(e)}")



if __name__ == "__main__":
    # infile = r'Z:\projects\onc-prj-shr1210\sub-csr\prt-323\00_docs\01_studydoc\03_shell\SHR-1210-III-323-TFL Shell-v0.6-20260809.DOCX'
    # extract_toc3_from_docx(infile)
    main()