# ============== enhanced_doc_processor_final.py ==============
# 最终增强版文档处理器 - 集成到原项目中

import logging
import re
from typing import List, Dict, Any, Optional
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
import config

logger = logging.getLogger(__name__)


class EnhancedQuestionExtractor:
    """增强版问题提取器"""
    
    def __init__(self):
        # 填空题模式
        self.fill_blank_patterns = [
            r'.*?[_]{3,}.*?',  # 连续下划线
            r'.*?[\(\（][^\)\）]*[\)\）].*?',  # 空括号
            r'.*?[：:]\s*$',  # 以冒号结尾
            r'.*?请填写.*?',   # 包含"请填写"
            r'.*?待填.*?',     # 包含"待填"
            r'.*?[。.]\s*[_]{2,}.*?',  # 句号后跟下划线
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
        ]
    
    def extract_questions(self, doc_path: str) -> List[Dict[str, Any]]:
        """提取所有类型的问题（表格+段落）"""
        try:
            doc = Document(doc_path)
            
            # 提取表格问题
            table_questions = self._extract_table_questions(doc)
            
            # 提取段落问题
            paragraph_questions = self._extract_paragraph_questions(doc)
            
            # 合并问题
            all_questions = table_questions + paragraph_questions
            
            # 分配唯一ID
            for i, question in enumerate(all_questions):
                question['question_id'] = i + 1
            
            logger.info(f"提取结果: 表格问题{len(table_questions)}个, 段落问题{len(paragraph_questions)}个, 总计{len(all_questions)}个")
            
            return all_questions
            
        except Exception as e:
            logger.error(f"提取问题时出错: {e}")
            return []
    
    def _extract_table_questions(self, doc: Document) -> List[Dict[str, Any]]:
        """提取表格问题"""
        questions = []
        
        for table_idx, table in enumerate(doc.tables):
            structure = self._analyze_table_structure(table)
            start_row = max(structure.get('data_start_row', 0), len(structure.get('header_rows', [])))
            
            for row_idx in range(start_row, len(table.rows)):
                row = table.rows[row_idx]
                
                for col_idx, cell in enumerate(row.cells):
                    cell_text = cell.text.strip()
                    
                    if self._is_placeholder_cell(cell_text):
                        field_name = self._find_field_name_for_cell(table, row_idx, col_idx, structure)
                        
                        if field_name:
                            questions.append({
                                'type': 'table',
                                'table_idx': table_idx,
                                'row_idx': row_idx,
                                'col_idx': col_idx,
                                'field_name': field_name,
                                'context': self._get_table_context(table, row_idx, col_idx, structure),
                                'original_content': cell_text
                            })
        
        return questions
    
    def _extract_paragraph_questions(self, doc: Document) -> List[Dict[str, Any]]:
        """提取段落问题"""
        questions = []
        
        for para_idx, paragraph in enumerate(doc.paragraphs):
            text = paragraph.text.strip()
            if not text or len(text) < 5:
                continue
            
            # 检查填空题
            for pattern in self.fill_blank_patterns:
                if re.search(pattern, text, re.IGNORECASE):
                    questions.append({
                        'type': 'paragraph_fill',
                        'paragraph_idx': para_idx,
                        'field_name': self._extract_field_name_from_text(text),
                        'text': text,
                        'context': self._get_paragraph_context(doc, para_idx)
                    })
                    break
            
            # 检查结构化问题
            for pattern in self.question_patterns:
                if re.search(pattern, text, re.IGNORECASE):
                    questions.append({
                        'type': 'paragraph_question',
                        'paragraph_idx': para_idx,
                        'field_name': self._extract_field_name_from_text(text),
                        'text': text,
                        'context': self._get_paragraph_context(doc, para_idx)
                    })
                    break
        
        return questions
    
    def _is_placeholder_cell(self, cell_text: str) -> bool:
        """检测占位符"""
        cell_text = cell_text.strip()
        
        if not cell_text:
            return True
        
        placeholder_patterns = [
            r'^[_]{3,}$', r'^[.]{3,}$', r'^[-]{3,}$', r'^\*+$',
            r'^[\(\（][）\)]*$', r'^请填写.*', r'^待填.*', r'^请说明.*'
        ]
        
        for pattern in placeholder_patterns:
            if re.match(pattern, cell_text, re.IGNORECASE):
                return True
        
        return len(cell_text) <= 3 and not re.match(r'^[a-zA-Z0-9\u4e00-\u9fff]+$', cell_text)
    
    def _analyze_table_structure(self, table) -> Dict[str, Any]:
        """分析表格结构"""
        structure = {'header_rows': [], 'data_start_row': 0, 'structure_type': 'unknown'}
        
        if not table.rows:
            return structure
        
        # 简化的结构分析
        for row_idx, row in enumerate(table.rows):
            row_cells = [cell.text.strip() for cell in row.cells]
            non_empty = [cell for cell in row_cells if cell and not self._is_placeholder_cell(cell)]
            
            if len(non_empty) >= len(row_cells) * 0.5:
                structure['header_rows'].append(row_idx)
            else:
                structure['data_start_row'] = row_idx
                break
        
        col_count = len(table.rows[0].cells) if table.rows else 0
        structure['structure_type'] = 'key_value' if col_count == 2 else 'multi_column'
        
        return structure
    
    def _find_field_name_for_cell(self, table, row_idx: int, col_idx: int, structure: Dict[str, Any]) -> Optional[str]:
        """找字段名"""
        # 左侧单元格
        if col_idx > 0:
            left_text = table.rows[row_idx].cells[col_idx - 1].text.strip()
            if left_text and not self._is_placeholder_cell(left_text):
                return left_text
        
        # 上方单元格
        if row_idx > 0:
            upper_text = table.rows[row_idx - 1].cells[col_idx].text.strip()
            if upper_text and not self._is_placeholder_cell(upper_text):
                return upper_text
        
        # 表头
        if structure['header_rows'] and col_idx < len(table.rows[0].cells):
            header_text = table.rows[0].cells[col_idx].text.strip()
            if header_text and not self._is_placeholder_cell(header_text):
                return header_text
        
        return f"字段_{row_idx}_{col_idx}"
    
    def _get_table_context(self, table, row_idx: int, col_idx: int, structure: Dict[str, Any]) -> str:
        """获取表格上下文"""
        context_parts = []
        
        # 当前行信息
        current_row = [cell.text.strip() for cell in table.rows[row_idx].cells]
        context_parts.append(f"当前行: {', '.join(current_row)}")
        
        return ' | '.join(context_parts)
    
    def _extract_field_name_from_text(self, text: str) -> str:
        """从文本提取字段名"""
        # 移除编号
        text = re.sub(r'^\d+[、.．]\s*', '', text)
        text = re.sub(r'^[(（]\d+[)）]\s*', '', text)
        
        # 提取主体
        if '：' in text or ':' in text:
            field_name = text.split('：')[0].split(':')[0].strip()
        elif '？' in text or '?' in text:
            field_name = text.split('？')[0].split('?')[0].strip()
        else:
            field_name = text[:30]
        
        return field_name[:50]
    
    def _get_paragraph_context(self, doc: Document, para_idx: int) -> str:
        """获取段落上下文"""
        context_parts = []
        
        if para_idx > 0:
            prev_text = doc.paragraphs[para_idx - 1].text.strip()
            if prev_text:
                context_parts.append(f"前段: {prev_text[:30]}")
        
        return ' | '.join(context_parts)


# 集成到原有接口
def extract_table_questions(doc_path: str) -> List[Dict[str, Any]]:
    """兼容原接口的增强版问题提取"""
    extractor = EnhancedQuestionExtractor()
    questions = extractor.extract_questions(doc_path)
    
    # 转换为原有格式（保持兼容性）
    converted_questions = []
    
    for q in questions:
        if q['type'] == 'table':
            converted_questions.append({
                'table_idx': q['table_idx'],
                'row_idx': q['row_idx'],
                'col_idx': q['col_idx'],
                'field_name': q['field_name'],
                'context': q['context']
            })
        else:
            # 对于段落问题，创建虚拟表格位置
            converted_questions.append({
                'table_idx': -1,  # 标记为非表格问题
                'row_idx': q.get('paragraph_idx', 0),
                'col_idx': 0,
                'field_name': q['field_name'],
                'context': q['context'],
                'paragraph_text': q.get('text', ''),
                'question_type': q['type']
            })
    
    return converted_questions


def get_table_context(table: Any, current_row_idx: int) -> str:
    """保持原有接口"""
    context = []
    
    if len(table.rows) > 0:
        headers = [cell.text.strip() for cell in table.rows[0].cells]
        context.append(f"表头: {', '.join(headers)}")
    
    if current_row_idx < len(table.rows):
        row_data = [cell.text.strip() for cell in table.rows[current_row_idx].cells]
        context.append(f"当前行: {', '.join(row_data)}")
    
    return ' | '.join(context)


def generate_smart_question(field_name: str, context: str, section_title: str = "") -> str:
    """增强版智能问题生成"""
    
    # 字段映射表
    field_mappings = {
        '公司名称': '请提供目标私募管理公司的完整名称',
        '法定代表人': '请提供该公司的法定代表人姓名',
        '统一社会信用代码': '请提供该公司的统一社会信用代码',
        '成立日期': '请提供该公司的成立日期',
        '注册资本': '请提供该公司的注册资本金额',
        '实缴资本': '请提供该公司的实缴资本金额',
        '注册地': '请提供该公司的注册地址',
        '办公地址': '请提供该公司的实际办公地址',
        '经营范围': '请提供该公司的经营范围',
        '股东': '请列出该公司的股东信息',
        '持股比例': '请提供股东的持股比例',
        '职务': '请提供该人员的职务',
        '教育背景': '请提供该人员的教育背景',
        '工作经历': '请提供该人员的工作经历',
        '基金名称': '请提供基金的名称',
        '基金规模': '请提供基金的规模',
        '投资策略': '请说明投资策略',
    }
    
    # 精确匹配
    for key, question in field_mappings.items():
        if key in field_name:
            return f"{question}（字段：{field_name}）"
    
    # 通用问题
    return f"请提供关于'{field_name}'的详细信息。上下文：{context[:100]}"


def process_and_fill_document(qa_chain: Any) -> bool:
    """增强版的文档处理和填充"""
    try:
        # 使用增强版提取器
        extractor = EnhancedQuestionExtractor()
        all_questions = extractor.extract_questions(config.INPUT_DOC_PATH)
        
        print(f"\n[增强版] 识别到 {len(all_questions)} 个需要填写的字段")
        
        if not all_questions:
            print("未找到需要填写的字段")
            return False
        
        # 打开文档
        doc = Document(config.INPUT_DOC_PATH)
        filled_count = 0
        
        for idx, q_info in enumerate(all_questions, 1):
            try:
                # 生成问题
                question = generate_smart_question(
                    q_info['field_name'],
                    q_info.get('context', ''),
                )
                
                print(f"\n[{idx}/{len(all_questions)}] 处理字段: '{q_info['field_name']}' [{q_info['type']}]")
                
                # 调用QA链
                response = qa_chain.invoke({"input": question})
                answer = response.get('answer', '').strip()
                
                if answer and "暂无相关信息" not in answer and len(answer) > 0:
                    # 填充答案
                    if q_info['type'] == 'table':
                        # 表格填充
                        table = doc.tables[q_info['table_idx']]
                        cell = table.rows[q_info['row_idx']].cells[q_info['col_idx']]
                        cell.text = ""
                        run = cell.paragraphs[0].add_run(answer)
                        
                        # 格式设置
                        run.font.name = '仿宋'
                        run.font.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
                        run.font.size = Pt(12)
                        
                    else:
                        # 段落填充（添加到段落末尾）
                        para = doc.paragraphs[q_info['paragraph_idx']]
                        para.add_run(f"\n【答案】{answer}")
                    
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
        print(f"\n填充完成！成功填充 {filled_count}/{len(all_questions)} 个字段")
        print(f"结果保存至: {output_path}")
        
        return True
        
    except Exception as e:
        logger.error(f"增强版处理文档时出错: {e}")
        return False


def format_output_document(doc_path: str) -> None:
    """格式化输出文档"""
    try:
        doc = Document(doc_path)
        
        # 设置默认样式
        style_normal = doc.styles['Normal']
        font_normal = style_normal.font
        font_normal.name = '仿宋'
        font_normal.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
        font_normal.size = Pt(12)
        
        # 应用到所有表格
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        paragraph.style = style_normal
        
        doc.save(doc_path)
        logger.info(f"文档格式化完成: {doc_path}")
        
    except Exception as e:
        logger.error(f"格式化文档时出错: {e}")


if __name__ == "__main__":
    # 测试增强版提取器
    doc_path = "questions_input.docx"
    if os.path.exists(doc_path):
        questions = extract_table_questions(doc_path)
        print(f"提取到 {len(questions)} 个问题")
        
        # 按类型统计
        table_count = sum(1 for q in questions if q.get('table_idx', -1) >= 0)
        paragraph_count = len(questions) - table_count
        
        print(f"表格问题: {table_count} 个")
        print(f"段落问题: {paragraph_count} 个")
        
        # 显示前10个问题
        for i, q in enumerate(questions[:100]):
            q_type = "表格" if q.get('table_idx', -1) >= 0 else "段落"
            print(f"{i+1}. [{q_type}] {q['field_name']}")
    else:
        print(f"文件 {doc_path} 不存在")