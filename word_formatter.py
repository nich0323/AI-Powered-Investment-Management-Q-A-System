#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Word 格式化引擎 - 中文公文/报告风格排版
只负责排版，不改写/增删任何正文内容
"""

import os
import sys
import logging
from typing import Optional, Tuple
from docx import Document
from docx.shared import Pt, Cm, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement

logger = logging.getLogger(__name__)


class WordFormatter:
    """Word 格式化引擎 - 中文公文/报告风格"""
    
    def __init__(self):
        self.applied_font = None
        self.font_fallback_reason = None
    
    def _detect_available_font(self) -> Tuple[str, str, Optional[str]]:
        """
        检测可用的仿宋字体
        返回: (font_name, east_asia_font, fallback_reason)
        """
        import platform
        system = platform.system()
        
        if system == 'Windows':
            # Windows 优先用 仿宋_GB2312
            preferred = '仿宋_GB2312'
            fallback = '仿宋'
        elif system == 'Darwin':  # macOS
            # macOS 优先用 FangSong
            preferred = 'FangSong'
            fallback = '仿宋'
        else:  # Linux 等
            preferred = '仿宋'
            fallback = '仿宋'
        
        # 简单检测：直接使用首选字体，若失败则回退
        # 注意：python-docx 无法真正检测字体是否安装，这里采用最佳实践
        try:
            # 尝试使用首选字体
            self.applied_font = preferred
            return (preferred, preferred, None)
        except:
            self.font_fallback_reason = f"首选字体 {preferred} 不可用，回退到 {fallback}"
            self.applied_font = fallback
            return (fallback, fallback, self.font_fallback_reason)
    
    def _set_run_font(self, run, font_name: str, font_size: Pt, bold: bool = False):
        """设置 run 的字体（同时设置中英文）"""
        run.font.name = font_name
        run.font.size = font_size
        
        # 强制设置加粗属性（确保能覆盖原有设置）
        run.bold = bold
        # 通过 XML 确保 bold 属性正确设置
        rPr = run._element.get_or_add_rPr()
        b_elem = rPr.find(qn('w:b'))
        if bold:
            if b_elem is None:
                b_elem = OxmlElement('w:b')
                rPr.insert(0, b_elem)
        else:
            # 不加粗时，移除 bold 元素
            if b_elem is not None:
                rPr.remove(b_elem)
            # 同时设置 bCs（复杂脚本加粗）
            bCs_elem = rPr.find(qn('w:bCs'))
            if bCs_elem is not None:
                rPr.remove(bCs_elem)
        
        # 设置东亚字体（确保中文使用仿宋）
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), font_name)
        rFonts.set(qn('w:hAnsi'), font_name)
        rFonts.set(qn('w:eastAsia'), font_name)
        rFonts.set(qn('w:cs'), font_name)
    
    def _set_paragraph_format(self, paragraph, font_name: str, font_size: Pt, 
                              line_spacing: float = 1.5,
                              space_before: Pt = Pt(0), space_after: Pt = Pt(0),
                              first_line_indent: Cm = None,
                              alignment = WD_ALIGN_PARAGRAPH.JUSTIFY,
                              bold: bool = False):
        """设置段落格式"""
        pf = paragraph.paragraph_format
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = line_spacing
        pf.space_before = space_before
        pf.space_after = space_after
        pf.alignment = alignment
        
        if first_line_indent:
            pf.first_line_indent = first_line_indent
        
        # 设置段落中所有 run 的字体
        for run in paragraph.runs:
            self._set_run_font(run, font_name, font_size, bold)
        
        # 如果段落没有 run，创建默认样式
        if not paragraph.runs and paragraph.text:
            # 保存原文本
            text = paragraph.text
            paragraph.clear()
            run = paragraph.add_run(text)
            self._set_run_font(run, font_name, font_size, bold)
    
    def _format_normal_paragraph(self, paragraph, font_name: str):
        """格式化正文段落"""
        self._set_paragraph_format(
            paragraph,
            font_name=font_name,
            font_size=Pt(12),  # 小四
            line_spacing=1.5,
            space_before=Pt(0),
            space_after=Pt(0),
            first_line_indent=Cm(0.74),  # 约2字符（12pt × 2 ≈ 0.74cm）
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            bold=False  # 正文不加粗
        )
    
    def _format_heading1(self, paragraph, font_name: str):
        """格式化标题1"""
        self._set_paragraph_format(
            paragraph,
            font_name=font_name,
            font_size=Pt(16),
            line_spacing=1.5,
            space_before=Pt(12),
            space_after=Pt(6),
            first_line_indent=None,
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            bold=True
        )
    
    def _format_heading2(self, paragraph, font_name: str):
        """格式化标题2"""
        self._set_paragraph_format(
            paragraph,
            font_name=font_name,
            font_size=Pt(14),
            line_spacing=1.5,
            space_before=Pt(10),
            space_after=Pt(4),
            first_line_indent=None,
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            bold=True
        )
    
    def _format_heading3(self, paragraph, font_name: str):
        """格式化标题3"""
        self._set_paragraph_format(
            paragraph,
            font_name=font_name,
            font_size=Pt(12),
            line_spacing=1.5,
            space_before=Pt(8),
            space_after=Pt(4),
            first_line_indent=None,
            alignment=WD_ALIGN_PARAGRAPH.LEFT,
            bold=True
        )
    
    def _format_table(self, table, font_name: str):
        """格式化表格"""
        for row_idx, row in enumerate(table.rows):
            is_header = (row_idx == 0)
            
            for cell in row.cells:
                # 设置垂直居中
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                
                for paragraph in cell.paragraphs:
                    pf = paragraph.paragraph_format
                    pf.space_before = Pt(0)
                    pf.space_after = Pt(0)
                    pf.line_spacing = 1.0
                    pf.first_line_indent = None
                    
                    # 表头居中，数据行左对齐
                    if is_header:
                        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    else:
                        pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    
                    for run in paragraph.runs:
                        self._set_run_font(run, font_name, Pt(10.5), bold=is_header)
                    
                    # 如果没有 run 但有文本
                    if not paragraph.runs and paragraph.text:
                        text = paragraph.text
                        paragraph.clear()
                        run = paragraph.add_run(text)
                        self._set_run_font(run, font_name, Pt(10.5), bold=is_header)
    
    def _remove_empty_paragraphs(self, doc):
        """删除空段落（去除空行）"""
        # 收集需要删除的空段落
        paragraphs_to_remove = []
        
        for paragraph in doc.paragraphs:
            # 检查段落是否为空（只包含空白字符或没有内容）
            text = paragraph.text.strip()
            if not text:
                paragraphs_to_remove.append(paragraph)
        
        # 删除空段落
        for paragraph in paragraphs_to_remove:
            p = paragraph._element
            p.getparent().remove(p)
    
    def _set_page_setup(self, doc):
        """设置页面格式"""
        for section in doc.sections:
            # 纸张：A4
            section.page_width = Cm(21.0)
            section.page_height = Cm(29.7)
            
            # 页边距
            section.top_margin = Cm(2.54)
            section.bottom_margin = Cm(2.54)
            section.left_margin = Cm(3.0)
            section.right_margin = Cm(2.5)
    
    def _is_heading(self, paragraph) -> Optional[int]:
        """判断段落是否为标题，返回标题级别（1/2/3）或 None"""
        style_name = paragraph.style.name if paragraph.style else ''
        
        # 检查样式名称
        if 'Heading 1' in style_name or style_name == '标题 1':
            return 1
        elif 'Heading 2' in style_name or style_name == '标题 2':
            return 2
        elif 'Heading 3' in style_name or style_name == '标题 3':
            return 3
        
        # 检查文本特征（中文公文常用格式）
        text = paragraph.text.strip()
        if not text:
            return None
        
        import re
        # 一级标题：一、二、三、...
        if re.match(r'^[一二三四五六七八九十]+[、．.]', text):
            return 1
        # 二级标题：（一）（二）...
        if re.match(r'^[（\(][一二三四五六七八九十]+[）\)]', text):
            return 2
        # 三级标题：1. 2. 3. 或 1、2、3、
        if re.match(r'^\d+[、．.\s]', text):
            return 3
        
        return None
    
    def format_document(self, input_docx: str, output_docx: str) -> dict:
        """
        格式化 Word 文档
        
        Args:
            input_docx: 输入文档路径
            output_docx: 输出文档路径
        
        Returns:
            dict: {
                'success': bool,
                'applied_font': str,
                'fallback_reason': str or None,
                'message': str
            }
        """
        result = {
            'success': False,
            'applied_font': None,
            'fallback_reason': None,
            'message': ''
        }
        
        try:
            # 检测可用字体
            font_name, east_asia_font, fallback_reason = self._detect_available_font()
            result['applied_font'] = font_name
            result['fallback_reason'] = fallback_reason
            
            # 打开文档
            doc = Document(input_docx)
            
            # 1. 设置页面格式
            self._set_page_setup(doc)
            
            # 2. 设置默认样式
            try:
                style_normal = doc.styles['Normal']
                font = style_normal.font
                font.name = font_name
                font.size = Pt(12)
                
                # 设置东亚字体
                rPr = style_normal.element.get_or_add_rPr()
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is None:
                    rFonts = OxmlElement('w:rFonts')
                    rPr.insert(0, rFonts)
                rFonts.set(qn('w:eastAsia'), font_name)
            except:
                pass
            
            # 3. 格式化所有段落
            for paragraph in doc.paragraphs:
                heading_level = self._is_heading(paragraph)
                
                if heading_level == 1:
                    self._format_heading1(paragraph, font_name)
                elif heading_level == 2:
                    self._format_heading2(paragraph, font_name)
                elif heading_level == 3:
                    self._format_heading3(paragraph, font_name)
                else:
                    self._format_normal_paragraph(paragraph, font_name)
            
            # 4. 格式化所有表格
            for table in doc.tables:
                self._format_table(table, font_name)
            
            # 5. 删除空段落（去除空行）
            self._remove_empty_paragraphs(doc)
            
            # 6. 保存文档
            doc.save(output_docx)
            
            result['success'] = True
            result['message'] = f"格式化完成。应用字体：{font_name}"
            if fallback_reason:
                result['message'] += f"（{fallback_reason}）"
            
            logger.info(result['message'])
            print(f"✅ {result['message']}")
            print(f"   输出文件：{output_docx}")
            
        except Exception as e:
            result['success'] = False
            result['message'] = f"格式化失败：{e}"
            logger.error(result['message'])
            print(f"❌ {result['message']}")
        
        return result


def format_output_document(input_docx: str, output_docx: str = None) -> dict:
    """
    便捷函数：格式化输出文档
    
    Args:
        input_docx: 输入文档路径
        output_docx: 输出文档路径（默认覆盖原文件）
    
    Returns:
        格式化结果
    """
    if output_docx is None:
        output_docx = input_docx
    
    formatter = WordFormatter()
    return formatter.format_document(input_docx, output_docx)


if __name__ == "__main__":
    # 命令行使用
    if len(sys.argv) < 2:
        print("用法: python word_formatter.py <input.docx> [output.docx]")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else input_file
    
    if not os.path.exists(input_file):
        print(f"❌ 文件不存在：{input_file}")
        sys.exit(1)
    
    result = format_output_document(input_file, output_file)
    sys.exit(0 if result['success'] else 1)

