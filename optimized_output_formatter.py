# ============== optimized_output_formatter.py ==============
# 优化输出格式处理器 - 解决JSON输出问题

import re
import json
import logging
from typing import Dict, Any, Optional, Tuple
from docx import Document
from docx.table import Table, _Cell
from docx.shared import Pt
from docx.oxml.ns import qn
from tabulate import tabulate

logger = logging.getLogger(__name__)


class SmartOutputFormatter:
    """智能输出格式处理器"""
    
    def __init__(self):
        # JSON检测模式
        self.json_patterns = [
            r'^\s*\{.*\}\s*$',  # 对象格式
            r'^\s*\[.*\]\s*$',  # 数组格式  
            r'```json\s*\{.*\}\s*```',  # 代码块格式
            r'```json\s*\[.*\]\s*```',  # 数组代码块
        ]
    
    def is_json_response(self, text: str) -> bool:
        """判断文本是否为JSON格式"""
        text = text.strip()
        
        # 检查JSON模式
        for pattern in self.json_patterns:
            if re.search(pattern, text, re.DOTALL | re.MULTILINE):
                return True
        
        # 尝试JSON解析
        try:
            json.loads(text.replace('```json', '').replace('```', '').strip())
            return True
        except:
            return False
    
    def determine_output_context(self, field_name: str, context: str, question_type: str = 'table') -> str:
        """判断输出应该用什么格式"""
        
        # 明确需要表格格式的字段
        table_fields = [
            '股东', '股东信息', '股权结构', '持股', '出资',
            '基金', '基金列表', '产品', '产品信息', 
            '人员', '团队', '管理人员', '投资人员',
            '财务', '财务数据', '业绩', '收益',
            '投资', '投资组合', '投资项目'
        ]
        
        # 明确需要段落格式的字段  
        paragraph_fields = [
            '公司名称', '法定代表人', '注册资本', '成立日期',
            '注册地', '办公地址', '经营范围', '统一社会信用代码',
            '投资策略', '风险控制', '投资理念', '公司简介'
        ]
        
        field_lower = field_name.lower()
        
        # 精确匹配
        for table_field in table_fields:
            if table_field in field_name:
                return 'table'
        
        for para_field in paragraph_fields:
            if para_field in field_name:
                return 'paragraph'
        
        # 根据上下文判断
        if '列表' in context or '多个' in context or '分别' in context:
            return 'table'
        elif '说明' in field_name or '简述' in field_name or '描述' in field_name:
            return 'paragraph'
        
        # 默认根据问题类型
        return 'table' if question_type == 'table' else 'paragraph'
    
    def format_answer_for_context(self, answer: str, field_name: str, context: str, question_type: str = 'table') -> str:
        """根据上下文智能格式化答案"""
        
        # 如果不是JSON，直接返回
        if not self.is_json_response(answer):
            return answer.strip()
        
        # 判断应该用什么格式输出
        target_format = self.determine_output_context(field_name, context, question_type)
        
        if target_format == 'table':
            return self.json_to_table_format(answer)
        else:
            return self.json_to_paragraph_format(answer)
    
    def json_to_table_format(self, json_str: str) -> str:
        """将JSON转换为表格格式（适合在Word表格单元格中显示）"""
        try:
            # 清理JSON字符串
            cleaned_json = json_str.replace("```json", "").replace("```", "").strip()
            data = json.loads(cleaned_json)
            
            # 处理不同的JSON结构
            if isinstance(data, dict):
                return self._dict_to_table_text(data)
            elif isinstance(data, list):
                return self._list_to_table_text(data)
            else:
                return str(data)
                
        except json.JSONDecodeError:
            return json_str
        except Exception as e:
            logger.error(f"JSON转表格格式失败: {e}")
            return json_str
    
    def json_to_paragraph_format(self, json_str: str) -> str:
        """将JSON转换为段落格式（自然文本）"""
        try:
            # 清理JSON字符串
            cleaned_json = json_str.replace("```json", "").replace("```", "").strip()
            data = json.loads(cleaned_json)
            
            # 处理不同的JSON结构
            if isinstance(data, dict):
                return self._dict_to_paragraph_text(data)
            elif isinstance(data, list):
                return self._list_to_paragraph_text(data)
            else:
                return str(data)
                
        except json.JSONDecodeError:
            return json_str
        except Exception as e:
            logger.error(f"JSON转段落格式失败: {e}")
            return json_str
    
    def _dict_to_table_text(self, data: dict) -> str:
        """将字典转换为表格文本"""
        if not data:
            return "暂无数据"
        
        # 如果是标准的表格数据结构
        if 'columns' in data and 'data' in data:
            columns = data['columns']
            rows = data['data']
            
            if not rows:
                return "暂无数据"
            
            # 生成简洁的表格文本
            result_lines = []
            for row in rows:
                if isinstance(row, dict):
                    row_text = []
                    for col in columns:
                        value = row.get(col, '')
                        if value:
                            row_text.append(f"{col}：{value}")
                    if row_text:
                        result_lines.append("；".join(row_text))
                else:
                    result_lines.append(str(row))
            
            return "\n".join(result_lines)
        
        # 普通字典
        else:
            items = []
            for key, value in data.items():
                if isinstance(value, (dict, list)):
                    continue  # 跳过复杂嵌套
                items.append(f"{key}：{value}")
            
            return "；".join(items) if items else str(data)
    
    def _list_to_table_text(self, data: list) -> str:
        """将列表转换为表格文本"""
        if not data:
            return "暂无数据"
        
        result_lines = []
        for i, item in enumerate(data, 1):
            if isinstance(item, dict):
                # 字典项：提取关键信息
                key_items = []
                for key, value in item.items():
                    if isinstance(value, (str, int, float)) and value:
                        key_items.append(f"{key}：{value}")
                
                if key_items:
                    result_lines.append(f"{i}. " + "；".join(key_items))
            else:
                result_lines.append(f"{i}. {item}")
        
        return "\n".join(result_lines)
    
    def _dict_to_paragraph_text(self, data: dict) -> str:
        """将字典转换为段落文本"""
        if not data:
            return "暂无相关信息"
        
        # 如果只有一个值，直接返回
        if len(data) == 1:
            key, value = next(iter(data.items()))
            if isinstance(value, (str, int, float)):
                return str(value)
        
        # 多个值：组织成自然语句
        sentences = []
        for key, value in data.items():
            if isinstance(value, (str, int, float)) and value:
                sentences.append(f"{key}为{value}")
        
        return "，".join(sentences) + "。" if sentences else str(data)
    
    def _list_to_paragraph_text(self, data: list) -> str:
        """将列表转换为段落文本"""
        if not data:
            return "暂无相关信息"
        
        # 如果是简单列表
        if all(isinstance(item, (str, int, float)) for item in data):
            if len(data) == 1:
                return str(data[0])
            else:
                return "、".join(str(item) for item in data)
        
        # 复杂列表：提取关键信息
        items = []
        for item in data:
            if isinstance(item, dict):
                # 提取字典的第一个有意义的值
                for key, value in item.items():
                    if isinstance(value, (str, int, float)) and value:
                        items.append(str(value))
                        break
            else:
                items.append(str(item))
        
        return "、".join(items) if items else str(data)


class OptimizedOutputPrompt:
    """优化的输出提示词模板"""
    
    @staticmethod
    def get_optimized_template() -> str:
        """获取优化的提示词模板"""
        return """你是一位专业的资产管理领域专家，负责回答关于企业和资产管理的各类问题。

任务要求：
1. 严格依据上下文作答，缺失时答“暂无相关信息”，不要编造。
2. 优先用简洁自然语言回答；只有在多条记录/结构化信息更清晰时，才额外提供表格JSON。
3. 输出格式规则（只能输出结果，禁止Markdown/代码块/解释/前后缀）：
   - 单一信息字段（如公司名称、法定代表人、注册资本等）：输出纯文本答案。
   - 多条记录/列表字段（如股东列表、基金产品、人员清单等）：先给一句简洁文本概述；若需要表格，追加 JSON，格式固定为：
     {{ "table_name": "可选表名", "columns": ["列1","列2",...], "data": [ {{ "列1": "值11", "列2": "值12" }}, {{ "列1": "值21", "列2": "值22" }} ] }}
   - 不要输出 Markdown 表格，不要输出代码块符号```，不要额外说明文字。
4. 数值和金额保持原始格式。

输出示例：
- 单一信息：北京某某投资管理有限公司
- 多条记录（文本+可选表格JSON）：
  股东A持股60%，出资1000万；股东B持股40%，出资667万
  {{ "columns":["股东","持股比例","出资"],"data":[{{"股东":"股东A","持股比例":"60%","出资":"1000万"}},{{"股东":"股东B","持股比例":"40%","出资":"667万"}}] }}

上下文信息:
{context}

问题: {input}

回答:"""


def test_formatter():
    """测试格式化器"""
    formatter = SmartOutputFormatter()
    
    # 测试JSON检测
    test_cases = [
        '{"name": "公司A", "capital": "1000万"}',
        '[{"股东": "A", "持股": "60%"}, {"股东": "B", "持股": "40%"}]',
        '```json\n{"公司名称": "测试公司"}\n```',
        '这是普通文本',
    ]
    
    print("=== JSON检测测试 ===")
    for case in test_cases:
        is_json = formatter.is_json_response(case)
        print(f"'{case[:30]}...' -> JSON: {is_json}")
    
    # 测试格式转换
    print("\n=== 格式转换测试 ===")
    
    # 表格格式测试
    json_data = '{"columns": ["股东", "持股比例"], "data": [{"股东": "股东A", "持股比例": "60%"}, {"股东": "股东B", "持股比例": "40%"}]}'
    table_result = formatter.format_answer_for_context(json_data, "股东信息", "", "table")
    print(f"表格格式: {table_result}")
    
    # 段落格式测试  
    json_simple = '{"公司名称": "北京测试公司", "注册资本": "1000万元"}'
    para_result = formatter.format_answer_for_context(json_simple, "公司名称", "", "paragraph")
    print(f"段落格式: {para_result}")


if __name__ == "__main__":
    test_formatter()