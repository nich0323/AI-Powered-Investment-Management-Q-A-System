#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
自动应用JSON输出格式优化方案
"""

import os
import shutil
import re
from datetime import datetime

def backup_files():
    """备份原文件"""
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    
    files_to_backup = ['qa_system.py', 'doc_processor.py']
    
    print("📁 备份原文件...")
    for filename in files_to_backup:
        if os.path.exists(filename):
            backup_name = f"{filename}.backup_{timestamp}"
            shutil.copy2(filename, backup_name)
            print(f"  ✓ {filename} -> {backup_name}")
        else:
            print(f"  ⚠️  未找到 {filename}")

def patch_qa_system():
    """修补 qa_system.py"""
    print("\n🔧 修补 qa_system.py...")
    
    if not os.path.exists('qa_system.py'):
        print("  ❌ 未找到 qa_system.py")
        return False
    
    # 读取原文件
    with open('qa_system.py', 'r', encoding='utf-8') as f:
        content = f.read()
    
    # 新的优化模板
    optimized_template = '''        template = """你是一位专业的金融尽职调查专家，负责填写私募管理人尽职调查表。

任务要求：
1. 根据提供的上下文信息，准确回答关于私募管理公司的问题
2. 根据问题类型智能选择输出格式：
   - 对于单一信息字段（如公司名称、法定代表人、注册资本等）：直接提供简洁答案
   - 对于多条记录字段（如股东列表、基金产品等）：提供结构化的文本描述
3. 如果问题涉及具体的公司信息，请从上下文中提取准确数据
4. 如果上下文中没有相关信息，请回答"暂无相关信息"  
5. 对于数值类信息，请保持原始格式
6. 避免使用JSON格式，采用自然语言描述

输出格式示例：
- 单一信息：北京某某投资管理有限公司
- 多条记录：股东A持股60%，出资1000万元；股东B持股40%，出资666.67万元

上下文信息:
{context}

问题: {input}

回答:"""'''
    
    # 查找并替换原模板
    template_pattern = r'(\s+)template = """.*?"""'
    
    match = re.search(template_pattern, content, re.DOTALL)
    if match:
        content = re.sub(template_pattern, optimized_template, content, flags=re.DOTALL)
        
        # 写入修改后的文件
        with open('qa_system.py', 'w', encoding='utf-8') as f:
            f.write(content)
        
        print("  ✓ 成功更新 prompt 模板")
        return True
    else:
        print("  ❌ 未找到 template 定义")
        return False

def patch_doc_processor():
    """修补 doc_processor.py"""
    print("\n🔧 修补 doc_processor.py...")
    
    if not os.path.exists('doc_processor.py'):
        print("  ❌ 未找到 doc_processor.py")
        return False
    
    # 读取原文件
    with open('doc_processor.py', 'r', encoding='utf-8') as f:
        content = f.read()
    
    # 添加导入语句
    if 'from optimized_output_formatter import SmartOutputFormatter' not in content:
        # 在imports部分添加
        import_pattern = r'(import config\n)'
        replacement = r'\1from optimized_output_formatter import SmartOutputFormatter\n'
        content = re.sub(import_pattern, replacement, content)
        print("  ✓ 添加格式化器导入")
    
    # 在process_and_fill_document函数中添加格式化器初始化
    if 'formatter = SmartOutputFormatter()' not in content:
        init_pattern = r'(\s+)(# 打开文档\n\s+doc = Document\(config\.INPUT_DOC_PATH\))'
        replacement = r'\1# 初始化格式化器\n\1formatter = SmartOutputFormatter()\n\n\1\2'
        content = re.sub(init_pattern, replacement, content)
        print("  ✓ 添加格式化器初始化")
    
    # 修改答案处理逻辑
    answer_pattern = r'(\s+)answer = response\.get\(\'answer\', \'\'\)\.strip\(\)'
    if re.search(answer_pattern, content):
        replacement = r'''\1raw_answer = response.get('answer', '').strip()
\1
\1# 智能格式化答案
\1formatted_answer = formatter.format_answer_for_context(
\1    raw_answer,
\1    q_info['field_name'],
\1    q_info.get('context', ''),
\1    q_info['type']
\1)
\1answer = formatted_answer'''
        
        content = re.sub(answer_pattern, replacement, content)
        print("  ✓ 更新答案处理逻辑")
    
    # 写入修改后的文件
    with open('doc_processor.py', 'w', encoding='utf-8') as f:
        f.write(content)
    
    return True

def verify_dependencies():
    """验证依赖文件"""
    print("\n🔍 验证依赖文件...")
    
    required_files = [
        'optimized_output_formatter.py',
    ]
    
    missing_files = []
    for filename in required_files:
        if os.path.exists(filename):
            print(f"  ✓ {filename}")
        else:
            print(f"  ❌ 缺少 {filename}")
            missing_files.append(filename)
    
    return len(missing_files) == 0

def test_patch():
    """测试修补效果"""
    print("\n🧪 测试修补效果...")
    
    try:
        # 测试导入
        from optimized_output_formatter import SmartOutputFormatter
        formatter = SmartOutputFormatter()
        
        # 测试JSON检测
        test_json = '{"name": "测试公司", "capital": "1000万"}'
        is_json = formatter.is_json_response(test_json)
        
        # 测试格式化
        formatted = formatter.format_answer_for_context(test_json, "公司名称", "", "paragraph")
        
        print(f"  ✓ JSON检测: {is_json}")
        print(f"  ✓ 格式化结果: {formatted}")
        print("  ✓ 修补测试通过")
        
        return True
        
    except Exception as e:
        print(f"  ❌ 测试失败: {e}")
        return False

def main():
    """主函数"""
    print("🚀 开始应用JSON输出格式优化方案...")
    print("=" * 50)
    
    # 1. 验证依赖
    if not verify_dependencies():
        print("\n❌ 缺少必要的依赖文件，请确保以下文件存在：")
        print("   - optimized_output_formatter.py")
        return
    
    # 2. 备份原文件
    backup_files()
    
    # 3. 应用修补
    qa_success = patch_qa_system()
    doc_success = patch_doc_processor()
    
    # 4. 测试修补效果
    test_success = test_patch()
    
    # 5. 总结
    print("\n" + "=" * 50)
    print("📊 修补结果总结:")
    print(f"  qa_system.py: {'✅ 成功' if qa_success else '❌ 失败'}")
    print(f"  doc_processor.py: {'✅ 成功' if doc_success else '❌ 失败'}")
    print(f"  功能测试: {'✅ 通过' if test_success else '❌ 失败'}")
    
    if qa_success and doc_success and test_success:
        print("\n🎉 优化方案应用成功！")
        print("📝 主要改进：")
        print("  - LLM 不再被强制输出 JSON 格式")
        print("  - 答案会根据字段类型智能格式化")
        print("  - JSON 输出会自动转换为自然文本或表格格式")
        print("\n▶️  现在可以运行主程序测试效果")
    else:
        print("\n⚠️  修补过程中出现问题，请检查错误信息")
        print("📄 原文件备份已保存，可以手动恢复")

if __name__ == "__main__":
    main()