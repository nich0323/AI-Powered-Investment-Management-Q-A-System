# ============== optimized_integration.py ==============
# 集成优化方案 - 解决JSON输出格式问题

"""
使用说明：
1. 这个文件包含了对原项目的优化修改
2. 主要修改点：
   - 优化 qa_system.py 中的 prompt 模板
   - 优化 doc_processor.py 中的答案处理逻辑
3. 直接替换相应文件中的函数即可

修改步骤：
1. 将 get_optimized_qa_setup() 中的内容替换到 qa_system.py 的 setup_qa_chain() 函数
2. 将 get_optimized_doc_processor() 中的内容替换到 doc_processor.py 的相应函数
"""

from optimized_output_formatter import SmartOutputFormatter, OptimizedOutputPrompt


def get_optimized_qa_setup():
    """
    优化的 qa_system.py 设置函数
    替换原 setup_qa_chain() 函数中的 template 部分
    """
    
    # 使用优化的提示词模板
    template = OptimizedOutputPrompt.get_optimized_template()
    
    return template


def get_optimized_doc_processing_logic():
    """
    优化的文档处理逻辑
    在 doc_processor.py 的 process_and_fill_document() 中使用
    """
    
    code_snippet = '''
def process_and_fill_document(qa_chain: Any) -> bool:
    """增强版的文档处理和填充 - 包含智能格式化"""
    try:
        # 导入格式化器
        from optimized_output_formatter import SmartOutputFormatter
        formatter = SmartOutputFormatter()
        
        # 使用增强版提取器
        extractor = EnhancedQuestionExtractor()
        all_questions = extractor.extract_questions(config.INPUT_DOC_PATH)
        
        print(f"\\n[增强版] 识别到 {len(all_questions)} 个需要填写的字段")
        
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
                
                print(f"\\n[{idx}/{len(all_questions)}] 处理字段: '{q_info['field_name']}' [{q_info['type']}]")
                
                # 调用QA链
                response = qa_chain.invoke({"input": question})
                raw_answer = response.get('answer', '').strip()
                
                # 🔥 关键改进：智能格式化答案
                formatted_answer = formatter.format_answer_for_context(
                    raw_answer,
                    q_info['field_name'],
                    q_info.get('context', ''),
                    q_info['type']
                )
                
                if formatted_answer and "暂无相关信息" not in formatted_answer and len(formatted_answer) > 0:
                    # 填充格式化后的答案
                    if q_info['type'] == 'table':
                        # 表格填充
                        table = doc.tables[q_info['table_idx']]
                        cell = table.rows[q_info['row_idx']].cells[q_info['col_idx']]
                        cell.text = ""
                        run = cell.paragraphs[0].add_run(formatted_answer)
                        
                        # 格式设置
                        run.font.name = '仿宋'
                        run.font.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋')
                        run.font.size = Pt(12)
                        
                    else:
                        # 段落填充
                        para = doc.paragraphs[q_info['paragraph_idx']]
                        para.add_run(f"\\n【答案】{formatted_answer}")
                    
                    print(f"  ✓ 成功填充: {formatted_answer[:50]}...")
                    filled_count += 1
                else:
                    print(f"  ✗ 未找到有效信息")
                    
            except Exception as e:
                logger.error(f"处理字段 '{q_info['field_name']}' 时出错: {e}")
                print(f"  ✗ 处理失败: {e}")
        
        # 保存文档
        output_path = config.OUTPUT_DOC_PATH.replace('.docx', '_optimized.docx')
        doc.save(output_path)
        print(f"\\n填充完成！成功填充 {filled_count}/{len(all_questions)} 个字段")
        print(f"结果保存至: {output_path}")
        
        return True
        
    except Exception as e:
        logger.error(f"优化版处理文档时出错: {e}")
        return False
    '''
    
    return code_snippet


def create_quick_patch_file():
    """创建快速修补文件"""
    
    patch_content = f'''
# ============== QUICK PATCH FOR JSON OUTPUT ISSUE ==============
# 快速修补JSON输出问题

# 1. 修改 qa_system.py 中的 template 变量（第97-112行）
# 将原来的 template 替换为：

OPTIMIZED_TEMPLATE = """{OptimizedOutputPrompt.get_optimized_template()}"""

# 2. 修改 doc_processor.py 中的答案处理（在第344-354行之间添加）

# 在文件顶部添加导入：
# from optimized_output_formatter import SmartOutputFormatter

# 在 process_and_fill_document 函数开始处添加：
# formatter = SmartOutputFormatter()

# 将第345行的：
# answer = response.get('answer', '').strip()
# 
# 替换为：
# raw_answer = response.get('answer', '').strip()
# answer = formatter.format_answer_for_context(
#     raw_answer,
#     q_info['field_name'], 
#     q_info.get('context', ''),
#     q_info['type']
# )

# 3. 如果需要更彻底的解决方案，请使用以下完整替换：

{get_optimized_doc_processing_logic()}
'''
    
    with open("QUICK_PATCH_INSTRUCTIONS.txt", "w", encoding="utf-8") as f:
        f.write(patch_content)
    
    print("快速修补说明已保存到 'QUICK_PATCH_INSTRUCTIONS.txt'")


if __name__ == "__main__":
    create_quick_patch_file()
    
    print("\\n=== 优化方案集成指南 ===")
    print("1. 确保 optimized_output_formatter.py 在项目目录中")
    print("2. 查看 QUICK_PATCH_INSTRUCTIONS.txt 获取详细修改说明") 
    print("3. 或者运行以下命令应用自动修补：")
    print("   python apply_optimization_patch.py")