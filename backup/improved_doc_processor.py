# ============== improved_doc_processor.py ==============
# 改进版的文档处理器

import logging
import re
from typing import List, Dict, Any, Optional, Tuple
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os

logger = logging.getLogger(__name__)


def is_placeholder_cell(cell_text: str) -> bool:
    """更全面的占位符检测"""
    cell_text = cell_text.strip()
    
    # 完全空白
    if not cell_text:
        return True
    
    # 各种空白字符组合
    if cell_text in ['', ' ', '\t', '\n', '\r', '\xa0']:
        return True
    
    # 常见占位符模式
    placeholder_patterns = [
        r'^[_]{3,}$',  # 连续下划线
        r'^[.]{3,}$',  # 连续省略号
        r'^[-]{3,}$',  # 连续短横线
        r'^\*+$',      # 连续星号
        r'^[\(\（][）\)]*$',  # 空括号
        r'^请填写.*',   # 请填写开头
        r'^待填.*',     # 待填开头
        r'^请说明.*',   # 请说明开头
        r'^\s*\*\s*$', # 单独的星号
    ]
    
    for pattern in placeholder_patterns:
        if re.match(pattern, cell_text, re.IGNORECASE):
            return True
    
    # 检查是否只包含特殊字符和空格
    if len(cell_text) <= 3 and not re.match(r'^[a-zA-Z0-9\u4e00-\u9fff]+$', cell_text):
        return True
    
    return False


def analyze_table_structure(table) -> Dict[str, Any]:
    """分析表格结构，识别表头、数据区域等"""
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
        
        # 如果这一行大部分单元格都不为空且不是占位符，可能是表头
        non_empty_cells = [cell for cell in row_cells if cell and not is_placeholder_cell(cell)]
        
        if len(non_empty_cells) >= len(row_cells) * 0.5:  # 超过50%的单元格有内容
            structure['header_rows'].append(row_idx)
        else:
            # 找到第一个非表头行，认为是数据开始行
            if not structure['data_start_row']:
                structure['data_start_row'] = row_idx
            break
    
    # 判断表格结构类型
    if structure['column_count'] == 2:
        structure['structure_type'] = 'key_value'  # 键值对结构
    elif structure['column_count'] > 2:
        structure['structure_type'] = 'multi_column'  # 多列结构
    
    return structure


def find_field_name_for_cell(table, row_idx: int, col_idx: int, structure: Dict[str, Any]) -> Optional[str]:
    """为给定的单元格找到对应的字段名"""
    
    # 策略1: 左侧单元格作为字段名 (适用于键值对结构)
    if col_idx > 0 and structure['structure_type'] == 'key_value':
        left_cell_text = table.rows[row_idx].cells[col_idx - 1].text.strip()
        if left_cell_text and not is_placeholder_cell(left_cell_text):
            return left_cell_text
    
    # 策略2: 上方单元格作为字段名 (适用于垂直结构)
    if row_idx > 0:
        upper_cell_text = table.rows[row_idx - 1].cells[col_idx].text.strip()
        if upper_cell_text and not is_placeholder_cell(upper_cell_text):
            return upper_cell_text
    
    # 策略3: 从表头中获取字段名 (适用于多列结构)
    if structure['header_rows'] and structure['structure_type'] == 'multi_column':
        for header_row_idx in structure['header_rows']:
            if col_idx < len(table.rows[header_row_idx].cells):
                header_text = table.rows[header_row_idx].cells[col_idx].text.strip()
                if header_text and not is_placeholder_cell(header_text):
                    return header_text
    
    # 策略4: 组合字段名 (使用行分类 + 列标题)
    row_category = ""
    if col_idx > 0:  # 第一列通常是分类
        row_category = table.rows[row_idx].cells[0].text.strip()
    
    col_header = ""
    if structure['header_rows']:
        for header_row_idx in structure['header_rows']:
            if col_idx < len(table.rows[header_row_idx].cells):
                col_header = table.rows[header_row_idx].cells[col_idx].text.strip()
                break
    
    if row_category and col_header:
        return f"{row_category}_{col_header}"
    elif row_category:
        return f"{row_category}_列{col_idx + 1}"
    elif col_header:
        return col_header
    
    return None


def enhanced_extract_table_questions(doc_path: str) -> List[Dict[str, Any]]:
    """增强版的表格问题提取函数"""
    try:
        doc = Document(doc_path)
        questions = []
        
        for table_idx, table in enumerate(doc.tables):
            logger.info(f"处理表格 {table_idx + 1}")
            
            # 分析表格结构
            structure = analyze_table_structure(table)
            logger.info(f"表格结构: {structure}")
            
            # 从数据行开始提取
            start_row = max(structure['data_start_row'], len(structure['header_rows']))
            
            for row_idx in range(start_row, len(table.rows)):
                row = table.rows[row_idx]
                
                for col_idx, cell in enumerate(row.cells):
                    cell_text = cell.text.strip()
                    
                    # 检查是否需要填写
                    if is_placeholder_cell(cell_text):
                        # 寻找字段名
                        field_name = find_field_name_for_cell(table, row_idx, col_idx, structure)
                        
                        if field_name:
                            questions.append({
                                'table_idx': table_idx,
                                'row_idx': row_idx,
                                'col_idx': col_idx,
                                'field_name': field_name,
                                'cell_content': cell_text,
                                'table_structure': structure['structure_type'],
                                'context': get_enhanced_table_context(table, row_idx, col_idx, structure)
                            })
                            
                            logger.info(f"发现字段: '{field_name}' 在表{table_idx + 1} 行{row_idx + 1} 列{col_idx + 1}")
        
        logger.info(f"总共提取到 {len(questions)} 个问题")
        return questions
        
    except Exception as e:
        logger.error(f"增强版提取表格问题时出错: {e}")
        return []


def get_enhanced_table_context(table, row_idx: int, col_idx: int, structure: Dict[str, Any]) -> str:
    """获取增强的表格上下文信息"""
    context_parts = []
    
    # 添加表格结构信息
    context_parts.append(f"表格类型: {structure['structure_type']}")
    
    # 添加表头信息
    if structure['header_rows']:
        headers = []
        for header_row_idx in structure['header_rows']:
            header_row = [cell.text.strip() for cell in table.rows[header_row_idx].cells]
            headers.extend(header_row)
        context_parts.append(f"表头: {', '.join(filter(None, headers))}")
    
    # 添加当前行信息
    current_row = [cell.text.strip() for cell in table.rows[row_idx].cells]
    context_parts.append(f"当前行: {', '.join(current_row)}")
    
    # 添加行分类信息（第一列）
    if col_idx > 0 and len(current_row) > 0:
        context_parts.append(f"行分类: {current_row[0]}")
    
    # 添加列信息
    if structure['header_rows'] and col_idx < len(table.rows[structure['header_rows'][0]].cells):
        col_header = table.rows[structure['header_rows'][0]].cells[col_idx].text.strip()
        if col_header:
            context_parts.append(f"列标题: {col_header}")
    
    return ' | '.join(context_parts)


def generate_enhanced_smart_question(field_name: str, context: str, table_structure: str = "") -> str:
    """生成增强的智能问题"""
    
    # 基础字段映射
    field_mappings = {
        # 基本信息
        '公司名称': '请提供目标私募管理公司的完整名称',
        '公司全称': '请提供目标私募管理公司的完整名称',
        '法定代表人': '请提供该公司的法定代表人姓名',
        '法人代表': '请提供该公司的法定代表人姓名',
        '统一社会信用代码': '请提供该公司的统一社会信用代码',
        '社会信用代码': '请提供该公司的统一社会信用代码',
        '成立日期': '请提供该公司的成立日期',
        '成立时间': '请提供该公司的成立时间',
        '注册资本': '请提供该公司的注册资本金额',
        '实缴资本': '请提供该公司的实缴资本金额',
        '注册地': '请提供该公司的注册地址',
        '注册地址': '请提供该公司的注册地址',
        '办公地址': '请提供该公司的实际办公地址',
        '经营范围': '请提供该公司的经营范围',
        
        # 股权信息
        '股东': '请列出该股东的名称',
        '股东名称': '请列出该股东的名称',
        '出资额': '请提供该股东的出资金额',
        '股本': '请提供该股东的出资额',
        '持股比例': '请提供该股东的持股比例',
        '出资比例': '请提供该股东的出资比例',
        
        # 人员信息
        '姓名': '请提供该人员的姓名',
        '职务': '请提供该人员的职务',
        '职位': '请提供该人员的职位',
        '主管内容': '请说明该人员的主要职责和管理内容',
        '职责': '请说明该人员的主要职责',
        '出生年月': '请提供该人员的出生年月',
        '教育背景': '请提供该人员的教育背景和学历信息',
        '工作经历': '请提供该人员的主要工作经历',
        '学历': '请提供该人员的最高学历',
        '从业年限': '请提供该人员在金融行业的从业年限',
        '入司年限': '请提供该人员加入公司的年限',
        
        # 基金信息
        '基金名称': '请提供基金的全称',
        '基金编号': '请提供基金的编号或代码',
        '基金规模': '请提供基金的管理规模',
        '投资策略': '请说明基金的投资策略',
        '业绩表现': '请提供基金的历史业绩表现',
        '风险等级': '请提供基金的风险等级',
        
        # 财务信息
        '资产': '请提供相关资产信息',
        '负债': '请提供相关负债信息',
        '收入': '请提供相关收入信息',
        '利润': '请提供相关利润信息',
        '净资产': '请提供净资产金额',
        '总资产': '请提供总资产金额',
    }
    
    # 精确匹配
    for key, question in field_mappings.items():
        if key == field_name:
            return f"{question}（字段：{field_name}）"
    
    # 模糊匹配
    for key, question in field_mappings.items():
        if key in field_name or field_name in key:
            return f"{question}（字段：{field_name}）"
    
    # 根据表格结构生成问题
    if table_structure == 'key_value':
        return f"请提供关于'{field_name}'的详细信息"
    elif table_structure == 'multi_column':
        return f"请填写表格中'{field_name}'字段的相关信息"
    else:
        return f"请提供关于'{field_name}'的信息。上下文：{context[:100]}..."


def process_and_fill_document_enhanced(qa_chain) -> bool:
    """使用增强版逻辑处理和填充文档"""
    try:
        import config
        
        # 打开输入文档
        doc = Document(config.INPUT_DOC_PATH)
        
        # 使用增强版提取方法
        questions = enhanced_extract_table_questions(config.INPUT_DOC_PATH)
        print(f"\n[增强版] 识别到 {len(questions)} 个需要填写的字段")
        
        if not questions:
            print("未找到需要填写的字段")
            return False
        
        filled_count = 0
        
        # 处理每个问题
        for idx, q_info in enumerate(questions, 1):
            try:
                # 生成智能问题
                question = generate_enhanced_smart_question(
                    q_info['field_name'],
                    q_info['context'],
                    q_info['table_structure']
                )
                
                print(f"\n[{idx}/{len(questions)}] 处理字段: '{q_info['field_name']}'")
                print(f"  表格类型: {q_info['table_structure']}")
                print(f"  生成的问题: {question[:100]}...")
                
                # 调用QA链获取答案
                response = qa_chain.invoke({"input": question})
                answer = response.get('answer', '').strip()
                
                # 验证答案
                if answer and "暂无相关信息" not in answer and len(answer) > 0:
                    # 填充答案到文档
                    table = doc.tables[q_info['table_idx']]
                    cell = table.rows[q_info['row_idx']].cells[q_info['col_idx']]
                    
                    # 清空单元格并填充新内容
                    cell.text = ""
                    run = cell.paragraphs[0].add_run(answer)
                    
                    # 设置字体格式
                    run.font.name = '仿宋'
                    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
                    run.font.size = Pt(12)
                    
                    print(f"  ✓ 成功填充: {answer[:50]}...")
                    filled_count += 1
                else:
                    print(f"  ✗ 未找到有效信息")
                    
            except Exception as e:
                logger.error(f"处理字段 '{q_info['field_name']}' 时出错: {e}")
                print(f"  ✗ 处理失败: {e}")
        
        # 保存文档
        output_path = config.OUTPUT_DOC_PATH.replace('.docx', '_enhanced.docx')
        doc.save(output_path)
        print(f"\n填充完成！成功填充 {filled_count}/{len(questions)} 个字段")
        print(f"结果保存至: {output_path}")
        
        return True
        
    except Exception as e:
        logger.error(f"增强版处理文档时发生严重错误: {e}")
        return False


if __name__ == "__main__":
    # 测试功能
    doc_path = "questions_input.docx"
    if os.path.exists(doc_path):
        questions = enhanced_extract_table_questions(doc_path)
        print(f"提取到 {len(questions)} 个问题")
        for i, q in enumerate(questions[:67]):
            print(f"{i+1}. {q['field_name']} (表{q['table_idx']+1} 行{q['row_idx']+1} 列{q['col_idx']+1})")
    else:
        print(f"文件 {doc_path} 不存在")