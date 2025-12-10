#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
分析Word文档中的非表格问题
识别段落中的填空题、问答题等
"""

import os
import re
from docx import Document
from typing import List, Dict, Any
import logging

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

def analyze_paragraph_content(doc_path: str):
    """分析Word文档中的段落内容，识别问题模式"""
    try:
        doc = Document(doc_path)
        
        print(f"\n=== 段落内容分析: {os.path.basename(doc_path)} ===")
        
        question_patterns = []
        fill_blanks = []
        structured_questions = []
        
        for para_idx, paragraph in enumerate(doc.paragraphs):
            text = paragraph.text.strip()
            if not text:
                continue
                
            # 检查各种问题模式
            
            # 1. 填空题模式 (包含下划线、括号等占位符)
            blank_patterns = [
                r'.*?[_]{3,}.*?',  # 包含连续下划线
                r'.*?[\(\（][^\)\）]*[\)\）].*?',  # 包含括号
                r'.*?[：:]\s*$',  # 以冒号结尾(可能后面要填写)
                r'.*?请填写.*?',   # 包含"请填写"
                r'.*?待填.*?',     # 包含"待填"
                r'.*?[。.]\s*[_]{2,}.*?',  # 句号后跟下划线
            ]
            
            for pattern in blank_patterns:
                if re.search(pattern, text, re.IGNORECASE):
                    fill_blanks.append({
                        'paragraph_idx': para_idx,
                        'text': text,
                        'pattern_type': 'fill_blank'
                    })
                    break
            
            # 2. 问答题模式
            question_indicators = [
                r'^\d+[、.．]\s*',  # 以数字编号开头
                r'^[(（]\d+[)）]\s*',  # 以括号数字开头
                r'^[一二三四五六七八九十]+[、.．]\s*',  # 以中文数字开头
                r'.*?[？?]\s*$',  # 以问号结尾
                r'^请.*?[：:]',  # 以"请"开头，冒号结尾
                r'^说明.*?[：:]',  # 以"说明"开头
                r'^简述.*?[：:]',  # 以"简述"开头
                r'^列举.*?[：:]',  # 以"列举"开头
            ]
            
            for pattern in question_indicators:
                if re.search(pattern, text, re.IGNORECASE):
                    structured_questions.append({
                        'paragraph_idx': para_idx,
                        'text': text,
                        'pattern_type': 'structured_question'
                    })
                    break
        
        print(f"发现填空题模式: {len(fill_blanks)} 个")
        print(f"发现结构化问题: {len(structured_questions)} 个")
        
        # 显示示例
        print(f"\n--- 填空题示例 ---")
        for i, item in enumerate(fill_blanks[:10]):
            print(f"{i+1}. [段落{item['paragraph_idx']+1}] {item['text'][:100]}...")
        
        print(f"\n--- 结构化问题示例 ---")
        for i, item in enumerate(structured_questions[:10]):
            print(f"{i+1}. [段落{item['paragraph_idx']+1}] {item['text'][:100]}...")
            
        return fill_blanks, structured_questions
        
    except Exception as e:
        logger.error(f"分析段落内容时出错: {e}")
        return [], []

def find_questions_in_text_boxes(doc_path: str):
    """查找文本框中的问题"""
    try:
        doc = Document(doc_path)
        
        # 检查文档中的所有元素，包括文本框
        # 注意：python-docx对文本框的支持有限，可能需要其他方法
        
        print(f"\n=== 文本框分析 ===")
        print("注意：python-docx对文本框支持有限，可能需要其他工具")
        
        return []
        
    except Exception as e:
        logger.error(f"分析文本框时出错: {e}")
        return []

def analyze_document_structure(doc_path: str):
    """分析整个文档结构"""
    try:
        doc = Document(doc_path)
        
        print(f"\n=== 完整文档结构分析 ===")
        print(f"总段落数: {len(doc.paragraphs)}")
        print(f"总表格数: {len(doc.tables)}")
        
        # 分析段落和表格的交错分布
        content_map = []
        
        # 获取所有内容元素的顺序
        for element in doc.element.body:
            if element.tag.endswith('p'):  # 段落
                # 找到对应的段落索引
                for i, para in enumerate(doc.paragraphs):
                    if para.element == element:
                        content_map.append(('paragraph', i, para.text.strip()[:50]))
                        break
            elif element.tag.endswith('tbl'):  # 表格
                # 找到对应的表格索引
                for i, table in enumerate(doc.tables):
                    if table.element == element:
                        content_map.append(('table', i, f"表格{i+1}"))
                        break
        
        print(f"\n--- 内容分布 ---")
        for i, (content_type, idx, preview) in enumerate(content_map[:20]):
            print(f"{i+1}. {content_type}[{idx}]: {preview}")
            
        return content_map
        
    except Exception as e:
        logger.error(f"分析文档结构时出错: {e}")
        return []

def main():
    """主函数"""
    doc_path = "questions_input.docx"
    
    if not os.path.exists(doc_path):
        print(f"错误: 找不到文件 '{doc_path}'")
        return
    
    # 1. 分析段落内容
    fill_blanks, structured_questions = analyze_paragraph_content(doc_path)
    
    # 2. 分析文本框内容
    text_box_questions = find_questions_in_text_boxes(doc_path)
    
    # 3. 分析整体文档结构
    content_map = analyze_document_structure(doc_path)
    
    # 4. 生成分析报告
    total_non_table_questions = len(fill_blanks) + len(structured_questions) + len(text_box_questions)
    
    print(f"\n" + "="*60)
    print(f"=== 非表格问题统计 ===")
    print(f"填空题模式: {len(fill_blanks)} 个")
    print(f"结构化问题: {len(structured_questions)} 个")
    print(f"文本框问题: {len(text_box_questions)} 个")
    print(f"总计非表格问题: {total_non_table_questions} 个")
    
    # 5. 保存分析结果
    with open("non_table_analysis.txt", "w", encoding="utf-8") as f:
        f.write("=== Word文档非表格内容分析报告 ===\n\n")
        
        f.write(f"填空题模式 ({len(fill_blanks)} 个):\n")
        for i, item in enumerate(fill_blanks):
            f.write(f"  {i+1}. [段落{item['paragraph_idx']+1}] {item['text']}\n")
        
        f.write(f"\n结构化问题 ({len(structured_questions)} 个):\n")
        for i, item in enumerate(structured_questions):
            f.write(f"  {i+1}. [段落{item['paragraph_idx']+1}] {item['text']}\n")
        
        f.write(f"\n内容分布:\n")
        for i, (content_type, idx, preview) in enumerate(content_map):
            f.write(f"  {i+1}. {content_type}[{idx}]: {preview}\n")
    
    print(f"\n分析报告已保存到 'non_table_analysis.txt'")

if __name__ == "__main__":
    main()