#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
高级表格格式化器 - 智能判断并生成Word表格
"""

import re
import json
import logging
from typing import Dict, Any, Optional, Tuple, List
from docx import Document
from docx.table import Table
from docx.shared import Pt, Inches
from docx.oxml.ns import qn
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH

logger = logging.getLogger(__name__)


class AdvancedTableFormatter:
    """高级表格格式化器"""
    
    def __init__(self):
        # JSON表格数据检测模式
        self.table_data_patterns = [
            r'"columns"\s*:\s*\[',  # 包含columns字段
            r'"data"\s*:\s*\[',     # 包含data字段  
            r'"rows"\s*:\s*\[',     # 包含rows字段
            r'\[\s*\{.*?".*?".*?:.*?".*?".*?\}', # 对象数组格式
        ]
        
        # 明确需要表格展示的字段
        self.table_required_fields = [
            '股东', '股东信息', '股东名单', '股权结构', '持股', '出资',
            '基金', '基金列表', '基金产品', '产品信息', '基金名单',
            '人员', '团队', '管理人员', '投资人员', '员工', '人员名单',
            '财务', '财务数据', '业绩', '收益', '财务指标',
            '投资', '投资组合', '投资项目', '项目列表',
            '历史', '记录', '明细', '清单'
        ]
    
    def should_create_table(self, json_str: str, field_name: str, context: str = "") -> bool:
        """判断是否应该创建表格"""
        
        # 1. 检查字段名是否需要表格展示
        for table_field in self.table_required_fields:
            if table_field in field_name:
                return True
        
        # 2. 检查JSON结构是否适合表格
        if self.is_structured_table_data(json_str):
            return True
        
        # 3. 检查上下文提示
        if any(keyword in context for keyword in ['列表', '多个', '分别', '明细', '清单']):
            return True
        
        return False
    
    def is_structured_table_data(self, json_str: str) -> bool:
        """检测JSON是否为结构化表格数据"""
        try:
            # 清理JSON字符串
            cleaned_json = json_str.replace("```json", "").replace("```", "").strip()
            data = json.loads(cleaned_json)
            
            # 检查是否为标准表格结构
            if isinstance(data, dict):
                # 标准格式：{"columns": [...], "data": [...]}
                if 'columns' in data and 'data' in data:
                    return True
                
                # 检查是否有多个键值对（可能是表格行）
                if len(data) > 2:
                    return True
            
            # 检查是否为对象数组
            if isinstance(data, list) and len(data) > 0:
                # 如果数组中都是字典，且字典有相同结构
                if all(isinstance(item, dict) for item in data):
                    if len(data) > 1:  # 多行数据
                        return True
                    elif len(data) == 1 and len(data[0]) > 2:  # 单行但多列
                        return True
            
            return False
            
        except (json.JSONDecodeError, Exception):
            return False
    
    def parse_table_data(self, json_str: str) -> Optional[Dict[str, Any]]:
        """解析表格数据"""
        try:
            cleaned_json = json_str.replace("```json", "").replace("```", "").strip()
            data = json.loads(cleaned_json)
            
            table_data = {
                'headers': [],
                'rows': [],
                'title': ''
            }
            
            if isinstance(data, dict):
                # 标准格式处理
                if 'columns' in data and 'data' in data:
                    table_data['headers'] = data['columns']
                    table_data['title'] = data.get('table_name', '')
                    
                    for row_dict in data['data']:
                        if isinstance(row_dict, dict):
                            row = [str(row_dict.get(col, '')) for col in table_data['headers']]
                            table_data['rows'].append(row)
                        else:
                            table_data['rows'].append([str(row_dict)])
                
                # 键值对格式转表格
                else:
                    table_data['headers'] = ['项目', '内容']
                    for key, value in data.items():
                        if not isinstance(value, (dict, list)):
                            table_data['rows'].append([str(key), str(value)])
            
            elif isinstance(data, list):
                # 对象数组格式
                if data and isinstance(data[0], dict):
                    # 从第一个对象提取列名
                    table_data['headers'] = list(data[0].keys())
                    
                    for item in data:
                        row = [str(item.get(col, '')) for col in table_data['headers']]
                        table_data['rows'].append(row)
                
                # 简单数组
                else:
                    table_data['headers'] = ['序号', '内容']
                    for i, item in enumerate(data, 1):
                        table_data['rows'].append([str(i), str(item)])
            
            return table_data if table_data['headers'] else None
            
        except (json.JSONDecodeError, Exception) as e:
            # 对于非JSON或不规范内容，记录为告警，避免在正常文本场景下产生误导性的报错
            logger.warning(f"解析表格数据失败: {e}")
            return None
    
    def create_word_table(self, doc: Document, table_data: Dict[str, Any], 
                         field_name: str = "", insert_after_element=None) -> Optional[Table]:
        """
        在Word文档中创建表格
        
        Args:
            doc: Word文档对象
            table_data: 表格数据 {'headers': [...], 'rows': [[...], ...]}
            field_name: 可选的表格标题
            insert_after_element: 可选，在此元素后插入表格（段落或表格的_element）
        """
        try:
            rows_count = len(table_data['rows']) + 1  # +1 for header
            cols_count = len(table_data['headers'])
            
            if rows_count == 1 or cols_count == 0:
                return None
            
            # 先创建表格（会添加到文档末尾）
            table = doc.add_table(rows=rows_count, cols=cols_count)
            table.style = 'Table Grid'
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            
            # 设置表头
            header_cells = table.rows[0].cells
            for i, header in enumerate(table_data['headers']):
                if i < len(header_cells):
                    cell = header_cells[i]
                    cell.text = str(header)
                    
                    # 表头样式
                    for paragraph in cell.paragraphs:
                        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for run in paragraph.runs:
                            run.bold = True
                            run.font.size = Pt(11)
                            run.font.name = '仿宋'
                            run.font.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
            
            # 填充数据行
            for row_idx, row_data in enumerate(table_data['rows'], 1):
                if row_idx < len(table.rows):
                    cells = table.rows[row_idx].cells
                    for col_idx, cell_data in enumerate(row_data):
                        if col_idx < len(cells):
                            cell = cells[col_idx]
                            cell.text = str(cell_data) if cell_data else ''
                            
                            # 数据行样式
                            for paragraph in cell.paragraphs:
                                paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
                                for run in paragraph.runs:
                                    run.font.size = Pt(11)
                                    run.font.name = '仿宋'
                                    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
            
            # 设置列宽
            for col in table.columns:
                col.width = Inches(1.5)
            
            # 🔥 如果指定了插入位置，把表格移动到该位置之后
            if insert_after_element is not None:
                # 从文档末尾移除表格元素
                tbl_element = table._tbl
                doc._body._body.remove(tbl_element)
                # 插入到指定元素之后
                insert_after_element.addnext(tbl_element)
            
            return table
            
        except Exception as e:
            logger.error(f"创建Word表格失败: {e}")
            return None
    
    def _extract_embedded_json(self, text: str) -> Tuple[str, Optional[str]]:
        """
        从混合文本中提取嵌入的JSON片段。
        返回 (前置文本, JSON字符串) 或 (原文本, None)
        """
        # 尝试匹配 { ... } 结构（包含 columns/data 的表格JSON）
        # 从后往前找最后一个 { 开始的JSON块
        json_start = -1
        brace_count = 0
        in_string = False
        escape_next = False
        
        # 先找可能的JSON起始位置（包含 "columns" 或 "table_name" 的 { ）
        for match in re.finditer(r'\{[^{}]*"(?:columns|table_name|data)"', text):
            potential_start = match.start()
            # 从这个位置开始尝试解析完整JSON
            for i in range(potential_start, len(text)):
                char = text[i]
                if escape_next:
                    escape_next = False
                    continue
                if char == '\\':
                    escape_next = True
                    continue
                if char == '"' and not escape_next:
                    in_string = not in_string
                    continue
                if in_string:
                    continue
                if char == '{':
                    if brace_count == 0:
                        json_start = i
                    brace_count += 1
                elif char == '}':
                    brace_count -= 1
                    if brace_count == 0 and json_start >= 0:
                        # 找到完整的JSON块
                        json_str = text[json_start:i+1]
                        try:
                            json.loads(json_str)
                            # 解析成功，提取前置文本
                            prefix_text = text[:json_start].strip()
                            return (prefix_text, json_str)
                        except:
                            # 解析失败，重置继续找
                            json_start = -1
                            brace_count = 0
                            break
        
        # 也尝试匹配 [ { ... } ] 数组格式
        for match in re.finditer(r'\[\s*\{', text):
            potential_start = match.start()
            bracket_count = 0
            brace_count = 0
            in_string = False
            escape_next = False
            
            for i in range(potential_start, len(text)):
                char = text[i]
                if escape_next:
                    escape_next = False
                    continue
                if char == '\\':
                    escape_next = True
                    continue
                if char == '"' and not escape_next:
                    in_string = not in_string
                    continue
                if in_string:
                    continue
                if char == '[':
                    bracket_count += 1
                elif char == ']':
                    bracket_count -= 1
                    if bracket_count == 0:
                        json_str = text[potential_start:i+1]
                        try:
                            json.loads(json_str)
                            prefix_text = text[:potential_start].strip()
                            return (prefix_text, json_str)
                        except:
                            break
                elif char == '{':
                    brace_count += 1
                elif char == '}':
                    brace_count -= 1
        
        return (text, None)

    def format_json_response(self, json_str: str, field_name: str, context: str = "") -> Dict[str, Any]:
        """格式化JSON响应，返回处理方式和内容"""
        
        result = {
            'should_create_table': False,
            'table_data': None,
            'text_content': '',
            'processing_type': 'text'
        }
        
        # 🔥 先检测是否是混合格式（文本 + 嵌入JSON）
        prefix_text, embedded_json = self._extract_embedded_json(json_str)
        
        if embedded_json:
            # 混合格式：文本 + JSON
            # 尝试解析嵌入的JSON为表格
            table_data = self.parse_table_data(embedded_json)
            
            if table_data and table_data['headers']:
                result['should_create_table'] = True
                result['table_data'] = table_data
                result['processing_type'] = 'table_and_text'
                
                # 保留前置文本描述，不再包含JSON
                if prefix_text:
                    result['text_content'] = prefix_text
                else:
                    # 无前置文本时用表格摘要
                    summary = self._table_to_text_summary(table_data)
                    result['text_content'] = summary if summary else "详见下方表格"
            else:
                # JSON解析失败，保留原文但尝试清理JSON部分
                result['text_content'] = prefix_text if prefix_text else json_str
                result['processing_type'] = 'text_fallback'
            
            return result
        
        # 非混合格式：判断是否为纯JSON
        looks_like_json = self.is_structured_table_data(json_str)

        # 始终尝试生成可读文本（优先文本回答）
        text_natural = self._json_to_natural_text(json_str)
        result['text_content'] = text_natural
        result['processing_type'] = 'text'

        # 只要识别到结构化JSON就尝试建表
        if looks_like_json:
            table_data = self.parse_table_data(json_str)
            
            if table_data and table_data['headers']:
                result['should_create_table'] = True
                result['table_data'] = table_data
                result['processing_type'] = 'table_and_text'
                
                # 生成更友好的文本摘要（避免直接输出JSON字符串）
                summary = self._table_to_text_summary(table_data)
                if summary:
                    result['text_content'] = summary
            else:
                # 解析失败，降级文本摘要
                result['text_content'] = self._json_to_text_fallback(json_str)
                result['processing_type'] = 'text_fallback'
        else:
            # 非结构化JSON，保持自然文本
            result['processing_type'] = 'text'
        
        return result
    
    def _json_to_text_fallback(self, json_str: str) -> str:
        """JSON转文本的备选方案"""
        try:
            cleaned_json = json_str.replace("```json", "").replace("```", "").strip()
            data = json.loads(cleaned_json)
            
            if isinstance(data, dict):
                items = []
                for key, value in data.items():
                    if not isinstance(value, (dict, list)):
                        items.append(f"{key}：{value}")
                return "；".join(items) if items else str(data)
            
            elif isinstance(data, list):
                items = []
                for i, item in enumerate(data, 1):
                    if isinstance(item, dict):
                        sub_items = []
                        for k, v in item.items():
                            if not isinstance(v, (dict, list)):
                                sub_items.append(f"{k}：{v}")
                        if sub_items:
                            items.append(f"{i}. " + "；".join(sub_items))
                    else:
                        items.append(f"{i}. {item}")
                return "\n".join(items) if items else str(data)
            
            return str(data)
            
        except:
            return json_str
    
    def _json_to_natural_text(self, json_str: str) -> str:
        """JSON转自然文本"""
        try:
            cleaned_json = json_str.replace("```json", "").replace("```", "").strip()
            data = json.loads(cleaned_json)
            
            if isinstance(data, dict):
                # 优先处理表格结构或键值对摘要，避免返回原始JSON
                if 'columns' in data and ('data' in data or 'rows' in data):
                    table_data = self.parse_table_data(json_str)
                    if table_data:
                        summary = self._table_to_text_summary(table_data)
                        if summary:
                            return summary
                    return self._json_to_text_fallback(json_str)

                if len(data) == 1:
                    key, value = next(iter(data.items()))
                    return str(value) if not isinstance(value, (dict, list)) else str(data)
                else:
                    items = []
                    for key, value in data.items():
                        if not isinstance(value, (dict, list)):
                            items.append(f"{key}为{value}")
                    return "，".join(items) + "。" if items else str(data)
            
            elif isinstance(data, list):
                # 对象数组或表格-like，转摘要
                if data and isinstance(data[0], dict):
                    table_like = {
                        'headers': list(data[0].keys()),
                        'rows': [[str(item.get(k, '')) for k in data[0].keys()] for item in data]
                    }
                    summary = self._table_to_text_summary(table_like)
                    if summary:
                        return summary
                    return self._json_to_text_fallback(json_str)

                if len(data) == 1:
                    return str(data[0])
                else:
                    return "、".join(str(item) for item in data if not isinstance(item, (dict, list)))
            
            return str(data)
            
        except:
            return json_str

    def _table_to_text_summary(self, table_data: Dict[str, Any]) -> str:
        """将解析后的表格数据生成简洁文本摘要"""
        try:
            headers = table_data.get('headers', [])
            rows = table_data.get('rows', [])
            
            if not headers or not rows:
                return ""
            
            lines = []
            # 仅取前若干行做摘要，避免过长
            max_lines = min(len(rows), 5)
            for i in range(max_lines):
                row = rows[i]
                pairs = []
                for h, v in zip(headers, row):
                    if v:
                        pairs.append(f"{h}：{v}")
                if pairs:
                    lines.append("，".join(pairs))
            
            return "；".join(lines)
        except Exception:
            return ""


def test_advanced_formatter():
    """测试高级格式化器"""
    formatter = AdvancedTableFormatter()
    
    print("🧪 测试高级表格格式化器...")
    
    # 测试数据
    test_cases = [
        {
            'json_str': '{"columns": ["股东", "持股比例"], "data": [{"股东": "张三", "持股比例": "60%"}, {"股东": "李四", "持股比例": "40%"}]}',
            'field_name': '股东信息',
            'expected_table': True
        },
        {
            'json_str': '{"公司名称": "北京某某投资管理有限公司"}',
            'field_name': '公司名称', 
            'expected_table': False
        },
        {
            'json_str': '[{"姓名": "张三", "职务": "总经理"}, {"姓名": "李四", "职务": "投资总监"}]',
            'field_name': '管理人员',
            'expected_table': True
        }
    ]
    
    for i, case in enumerate(test_cases, 1):
        print(f"\n测试 {i}: {case['field_name']}")
        
        result = formatter.format_json_response(
            case['json_str'], 
            case['field_name']
        )
        
        print(f"  应该创建表格: {result['should_create_table']} (期望: {case['expected_table']})")
        print(f"  处理类型: {result['processing_type']}")
        
        if result['should_create_table']:
            print(f"  表格数据: {len(result['table_data']['headers'])}列, {len(result['table_data']['rows'])}行")
        else:
            print(f"  文本内容: {result['text_content'][:50]}...")


if __name__ == "__main__":
    test_advanced_formatter()