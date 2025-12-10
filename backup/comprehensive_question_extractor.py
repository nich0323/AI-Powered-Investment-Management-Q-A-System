#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
综合问题提取器 - 同时处理表格和非表格问题
解决原项目中问题提取不全的问题
"""

import os
import re
import logging
from typing import List, Dict, Any, Optional, Tuple
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

logger = logging.getLogger(__name__)


class ComprehensiveQuestionExtractor:
    """综合问题提取器类"""
    
    def __init__(self):
        # 填空题模式
        self.fill_blank_patterns = [
            r'.*?[_]{3,}.*?',  # 连续下划线
            r'.*?[\(\（][^\)\）]*[\)\）].*?',  # 空括号或待填括号
            r'.*?[：:]\s*$',  # 以冒号结尾
            r'.*?请填写.*?',   # 包含"请填写"
            r'.*?待填.*?',     # 包含"待填"
            r'.*?[。.]\s*[_]{2,}.*?',  # 句号后跟下划线
            r'.*?[\[][\s]*[\]].*?',  # 空方括号
            r'.*?[{｛][^\}｝]*[}｝].*?',  # 空大括号或待填大括号
        ]
        
        # 问答题模式
        self.question_patterns = [
            r'^\d+[、.．]\s*',  # 数字编号
            r'^[(（]\d+[)）]\s*',  # 括号数字
            r'^[一二三四五六七八九十百]+[、.．]\s*',  # 中文数字
            r'.*?[？?]\s*$',  # 问号结尾
            r'^请.*?[：:]',  # "请"开头
            r'^说明.*?[：:]',  # "说明"开头
            r'^简述.*?[：:]',  # "简述"开头
            r'^列举.*?[：:]',  # "列举"开头
            r'^阐述.*?[：:]',  # "阐述"开头
            r'^分析.*?[：:]',  # "分析"开头
            r'^描述.*?[：:]',  # "描述"开头
        ]
        
        # 占位符检测模式
        self.placeholder_patterns = [
            r'^[_]{3,}$',      # 连续下划线
            r'^[.]{3,}$',      # 连续省略号
            r'^[-]{3,}$',      # 连续短横线
            r'^\*+$',          # 连续星号
            r'^[\(\（][）\)]*$', # 空括号
            r'^请填写.*',       # 请填写开头
            r'^待填.*',         # 待填开头
            r'^请说明.*',       # 请说明开头
            r'^\s*\*\s*$',     # 单独星号
            r'^[\[\【][^\]\】]*[\]\】]$',  # 方括号
        ]
    
    def extract_table_questions(self, doc: Document) -> List[Dict[str, Any]]:
        """提取表格中的问题（改进版）"""
        questions = []
        
        for table_idx, table in enumerate(doc.tables):
            # 分析表格结构
            structure = self._analyze_table_structure(table)
            
            # 从数据行开始提取
            start_row = max(structure.get('data_start_row', 0), len(structure.get('header_rows', [])))
            
            for row_idx in range(start_row, len(table.rows)):
                row = table.rows[row_idx]
                
                for col_idx, cell in enumerate(row.cells):
                    cell_text = cell.text.strip()
                    
                    # 检查是否需要填写
                    if self._is_placeholder_cell(cell_text):
                        field_name = self._find_field_name_for_cell(table, row_idx, col_idx, structure)
                        
                        if field_name:
                            questions.append({
                                'type': 'table',
                                'table_idx': table_idx,
                                'row_idx': row_idx,
                                'col_idx': col_idx,
                                'field_name': field_name,
                                'cell_content': cell_text,
                                'table_structure': structure.get('structure_type', 'unknown'),
                                'context': self._get_table_context(table, row_idx, col_idx, structure),
                                'location': f"表{table_idx + 1}_行{row_idx + 1}_列{col_idx + 1}"
                            })
        
        return questions
    
    def extract_paragraph_questions(self, doc: Document) -> List[Dict[str, Any]]:
        """提取段落中的问题"""
        questions = []
        
        for para_idx, paragraph in enumerate(doc.paragraphs):
            text = paragraph.text.strip()
            if not text:
                continue
            
            # 检查填空题模式
            for pattern in self.fill_blank_patterns:
                if re.search(pattern, text, re.IGNORECASE):
                    questions.append({
                        'type': 'fill_blank',
                        'paragraph_idx': para_idx,
                        'text': text,
                        'field_name': self._extract_field_name_from_text(text),
                        'context': self._get_paragraph_context(doc, para_idx),
                        'location': f"段落{para_idx + 1}"
                    })
                    break  # 避免重复匹配
            
            # 检查结构化问题
            for pattern in self.question_patterns:
                if re.search(pattern, text, re.IGNORECASE):
                    questions.append({
                        'type': 'structured_question',
                        'paragraph_idx': para_idx,
                        'text': text,
                        'field_name': self._extract_field_name_from_text(text),
                        'context': self._get_paragraph_context(doc, para_idx),
                        'location': f"段落{para_idx + 1}"
                    })
                    break  # 避免重复匹配
        
        return questions
    
    def extract_all_questions(self, doc_path: str) -> List[Dict[str, Any]]:
        """提取所有类型的问题"""
        try:
            doc = Document(doc_path)
            
            # 提取表格问题
            table_questions = self.extract_table_questions(doc)
            
            # 提取段落问题
            paragraph_questions = self.extract_paragraph_questions(doc)
            
            # 合并所有问题
            all_questions = table_questions + paragraph_questions
            
            # 给每个问题分配唯一ID
            for i, question in enumerate(all_questions):
                question['question_id'] = i + 1
            
            logger.info(f"总共提取到 {len(all_questions)} 个问题")
            logger.info(f"表格问题: {len(table_questions)} 个")
            logger.info(f"段落问题: {len(paragraph_questions)} 个")
            
            return all_questions
            
        except Exception as e:
            logger.error(f"提取问题时出错: {e}")
            return []
    
    def _is_placeholder_cell(self, cell_text: str) -> bool:
        """检测是否为占位符单元格"""
        cell_text = cell_text.strip()
        
        if not cell_text:
            return True
        
        if cell_text in ['', ' ', '\t', '\n', '\r', '\xa0']:
            return True
        
        for pattern in self.placeholder_patterns:
            if re.match(pattern, cell_text, re.IGNORECASE):
                return True
        
        # 检查是否只包含特殊字符
        if len(cell_text) <= 3 and not re.match(r'^[a-zA-Z0-9\u4e00-\u9fff]+$', cell_text):
            return True
        
        return False
    
    def _analyze_table_structure(self, table) -> Dict[str, Any]:
        """分析表格结构"""
        structure = {
            'header_rows': [],
            'data_start_row': 0,
            'column_count': 0,
            'row_count': len(table.rows),
            'structure_type': 'unknown'
        }
        
        if not table.rows:
            return structure
        
        structure['column_count'] = len(table.rows[0].cells)
        
        # 识别表头行
        for row_idx, row in enumerate(table.rows):
            row_cells = [cell.text.strip() for cell in row.cells]
            non_empty_cells = [cell for cell in row_cells if cell and not self._is_placeholder_cell(cell)]
            
            if len(non_empty_cells) >= len(row_cells) * 0.5:
                structure['header_rows'].append(row_idx)
            else:
                if not structure['data_start_row']:
                    structure['data_start_row'] = row_idx
                break
        
        # 判断结构类型
        if structure['column_count'] == 2:
            structure['structure_type'] = 'key_value'
        elif structure['column_count'] > 2:
            structure['structure_type'] = 'multi_column'
        
        return structure
    
    def _find_field_name_for_cell(self, table, row_idx: int, col_idx: int, structure: Dict[str, Any]) -> Optional[str]:
        """为单元格找到对应的字段名"""
        
        # 策略1: 左侧单元格
        if col_idx > 0:
            left_cell_text = table.rows[row_idx].cells[col_idx - 1].text.strip()
            if left_cell_text and not self._is_placeholder_cell(left_cell_text):
                return left_cell_text
        
        # 策略2: 上方单元格
        if row_idx > 0:
            upper_cell_text = table.rows[row_idx - 1].cells[col_idx].text.strip()
            if upper_cell_text and not self._is_placeholder_cell(upper_cell_text):
                return upper_cell_text
        
        # 策略3: 表头匹配
        if structure['header_rows']:
            for header_row_idx in structure['header_rows']:
                if col_idx < len(table.rows[header_row_idx].cells):
                    header_text = table.rows[header_row_idx].cells[col_idx].text.strip()
                    if header_text and not self._is_placeholder_cell(header_text):
                        return header_text
        
        # 策略4: 组合命名
        row_category = ""
        if col_idx > 0:
            row_category = table.rows[row_idx].cells[0].text.strip()
        
        if row_category and not self._is_placeholder_cell(row_category):
            return f"{row_category}_列{col_idx + 1}"
        
        return f"表{table.rows.index(table.rows[row_idx]) + 1}_行{row_idx + 1}_列{col_idx + 1}"
    
    def _get_table_context(self, table, row_idx: int, col_idx: int, structure: Dict[str, Any]) -> str:
        """获取表格上下文"""
        context_parts = []
        
        context_parts.append(f"表格类型: {structure['structure_type']}")
        
        # 表头信息
        if structure['header_rows']:
            headers = []
            for header_row_idx in structure['header_rows']:
                header_row = [cell.text.strip() for cell in table.rows[header_row_idx].cells]
                headers.extend(header_row)
            context_parts.append(f"表头: {', '.join(filter(None, headers))}")
        
        # 当前行信息
        current_row = [cell.text.strip() for cell in table.rows[row_idx].cells]
        context_parts.append(f"当前行: {', '.join(current_row)}")
        
        return ' | '.join(context_parts)
    
    def _extract_field_name_from_text(self, text: str) -> str:
        """从文本中提取字段名"""
        # 移除编号
        text = re.sub(r'^\d+[、.．]\s*', '', text)
        text = re.sub(r'^[(（]\d+[)）]\s*', '', text)
        text = re.sub(r'^[一二三四五六七八九十百]+[、.．]\s*', '', text)
        
        # 提取问题主体
        if '：' in text or ':' in text:
            field_name = text.split('：')[0].split(':')[0].strip()
        elif '？' in text or '?' in text:
            field_name = text.split('？')[0].split('?')[0].strip()
        else:
            # 取前面的关键词
            words = text.split()
            if words:
                field_name = words[0]
            else:
                field_name = text[:20] + "..."
        
        return field_name[:50]  # 限制长度
    
    def _get_paragraph_context(self, doc: Document, para_idx: int) -> str:
        """获取段落上下文"""
        context_parts = []
        
        # 前一段落
        if para_idx > 0:
            prev_text = doc.paragraphs[para_idx - 1].text.strip()
            if prev_text:
                context_parts.append(f"前段: {prev_text[:50]}")
        
        # 后一段落
        if para_idx < len(doc.paragraphs) - 1:
            next_text = doc.paragraphs[para_idx + 1].text.strip()
            if next_text:
                context_parts.append(f"后段: {next_text[:50]}")
        
        return ' | '.join(context_parts)
    
    def generate_enhanced_question(self, question_info: Dict[str, Any]) -> str:
        """为问题生成增强的查询语句"""
        
        question_type = question_info['type']
        field_name = question_info['field_name']
        context = question_info.get('context', '')
        
        # 基础问题模板
        base_templates = {
            'table': f"请提供表格中'{field_name}'字段的相关信息",
            'fill_blank': f"请填写关于'{field_name}'的信息",
            'structured_question': f"请回答关于'{field_name}'的问题"
        }
        
        # 根据字段名优化问题
        field_mappings = {
            '公司名称': '请提供目标私募管理公司的完整名称',
            '法定代表人': '请提供该公司的法定代表人姓名',
            '注册资本': '请提供该公司的注册资本金额',
            '成立日期': '请提供该公司的成立日期',
            '经营范围': '请提供该公司的经营范围',
            '股东': '请列出该公司的股东信息',
            '持股比例': '请提供股东的持股比例',
        }
        
        # 精确匹配
        for key, template in field_mappings.items():
            if key in field_name:
                return f"{template}（字段：{field_name}）"
        
        # 使用基础模板
        base_question = base_templates.get(question_type, f"请提供关于'{field_name}'的信息")
        
        return f"{base_question}。上下文：{context[:100]}"


def main():
    """测试综合提取器"""
    doc_path = "questions_input.docx"
    
    if not os.path.exists(doc_path):
        print(f"错误: 找不到文件 '{doc_path}'")
        return
    
    # 创建提取器
    extractor = ComprehensiveQuestionExtractor()
    
    # 提取所有问题
    questions = extractor.extract_all_questions(doc_path)
    
    print(f"\n=== 综合问题提取结果 ===")
    print(f"总问题数: {len(questions)}")
    
    # 按类型统计
    type_counts = {}
    for q in questions:
        q_type = q['type']
        type_counts[q_type] = type_counts.get(q_type, 0) + 1
    
    for q_type, count in type_counts.items():
        print(f"{q_type}: {count} 个")
    
    # 显示前20个问题
    print(f"\n--- 前20个问题示例 ---")
    for i, q in enumerate(questions[:20]):
        print(f"{i+1}. [{q['type']}] {q['field_name']} - {q['location']}")
    
    # 保存结果
    with open("comprehensive_extraction_results.txt", "w", encoding="utf-8") as f:
        f.write("=== 综合问题提取结果 ===\n\n")
        f.write(f"总问题数: {len(questions)}\n\n")
        
        for q_type, count in type_counts.items():
            f.write(f"{q_type}: {count} 个\n")
        
        f.write(f"\n详细问题列表:\n")
        for i, q in enumerate(questions):
            f.write(f"{i+1}. [{q['type']}] {q['field_name']} - {q['location']}\n")
            if 'text' in q:
                f.write(f"    原文: {q['text'][:100]}...\n")
            f.write(f"    生成问题: {extractor.generate_enhanced_question(q)}\n\n")
    
    print(f"\n详细结果已保存到 'comprehensive_extraction_results.txt'")


if __name__ == "__main__":
    main()