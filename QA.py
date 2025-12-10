# ============== QA.py ==============
# QA.py (优化版本主程序)

import os
import sys
import shutil
from pathlib import Path
from dotenv import load_dotenv
import logging

import config
from data_processor import process_training_data
from qa_system import setup_qa_chain, run_qa_interaction
from doc_processor import process_and_fill_document

# 设置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


def print_banner():
    """打印程序横幅"""
    print("\n" + "="*70)
    print("          私募管理人尽职调查智能填表系统")
    print("                  (通义千问 Qwen 版)")
    print("="*70)


def initialize_environment() -> bool:
    """加载环境变量并验证API密钥"""
    load_dotenv()
    
    api_key = os.getenv(config.API_KEY_NAME)
    if not api_key:
        print(f"\n❌ 错误：未找到API Key '{config.API_KEY_NAME}'")
        print(f"请执行以下步骤：")
        print(f"1. 创建 .env 文件")
        print(f"2. 添加以下内容：{config.API_KEY_NAME}=sk-你的密钥")
        print(f"3. 确保密钥有效")
        return False
    
    # 验证API密钥格式
    if not api_key.startswith('sk-'):
        print(f"⚠️  警告：API密钥格式可能不正确（应以'sk-'开头）")
    
    print("✅ API Key加载成功")
    return True


def check_project_structure() -> bool:
    """检查项目结构和必要文件"""
    print("\n📁 检查项目结构...")
    
    # 创建必要的目录
    Path(config.TRAINING_DATA_DIR).mkdir(exist_ok=True)
    Path(config.DB_DIRECTORY).parent.mkdir(exist_ok=True)
    
    # 检查训练数据
    data_files = [
        f for f in os.listdir(config.TRAINING_DATA_DIR)
        if f.endswith(('.xlsx', '.xls', '.docx')) and not f.startswith('~$')
    ]
    
    if not data_files:
        print(f"⚠️  '{config.TRAINING_DATA_DIR}' 目录中没有数据文件")
        print(f"   请添加 Excel (.xlsx/.xls) 或 Word (.docx) 文件")
        return False
    
    print(f"✅ 找到 {len(data_files)} 个数据文件")
    
    # 检查输入模板
    if not os.path.exists(config.INPUT_DOC_PATH):
        print(f"⚠️  未找到问卷模板 '{config.INPUT_DOC_PATH}'")
        print(f"   请确保该文件存在")
        return False
    
    print(f"✅ 找到问卷模板")
    
    return True


def handle_database_rebuild() -> bool:
    """处理数据库重建逻辑"""
    if os.path.exists(config.DB_DIRECTORY):
        print(f"\n📊 检测到已存在的数据库: {config.DB_DIRECTORY}")
        
        # 获取数据库信息
        db_size = sum(
            os.path.getsize(os.path.join(dirpath, filename))
            for dirpath, _, filenames in os.walk(config.DB_DIRECTORY)
            for filename in filenames
        ) / (1024 * 1024)  # 转换为MB
        
        print(f"   数据库大小: {db_size:.2f} MB")
        
        choice = input("\n是否清空并重新构建数据库？(y/n, 默认n): ").strip().lower()
        
        if choice == 'y':
            print("🗑️  正在删除旧数据库...")
            shutil.rmtree(config.DB_DIRECTORY)
            print("✅ 旧数据库已删除")
            return True
        else:
            print("✅ 使用现有数据库")
            return False
    else:
        print("\n📊 未检测到数据库，将创建新数据库")
        return True


def select_run_mode() -> str:
    """选择运行模式"""
    print("\n" + "="*30 + " 选择运行模式 " + "="*30)
    print("1. 🤖 自动填写尽职调查表")
    print("2. 💬 交互式问答")
    print("3. 🔄 两者都运行")
    print("4. 🚪 退出程序")
    
    mode = input("\n请选择模式 (1/2/3/4, 默认1): ").strip() or "1"
    
    if mode not in ["1", "2", "3", "4"]:
        print("⚠️  无效选择，使用默认模式1")
        return "1"
    
    return mode


def main():
    """主程序入口"""
    try:
        print_banner()
        
        # 步骤1: 初始化环境
        if not initialize_environment():
            print("\n❌ 环境初始化失败，程序退出")
            return 1
        
        # 步骤2: 检查项目结构
        if not check_project_structure():
            print("\n⚠️  请准备好必要的文件后重新运行")
            return 1
        
        # 步骤3: 处理数据库
        rebuild_db = handle_database_rebuild()
        
        if rebuild_db:
            print("\n🔨 构建向量数据库...")
            if not process_training_data():
                print("❌ 数据库构建失败")
                return 1
            print("✅ 数据库构建成功")
        
        # 步骤4: 初始化问答系统
        print("\n🤖 初始化问答系统...")
        qa_chain = setup_qa_chain()
        
        if not qa_chain:
            print("❌ 问答系统初始化失败")
            print("请检查：")
            print("1. API密钥是否正确")
            print("2. 网络连接是否正常")
            print("3. 向量数据库是否损坏")
            return 1
        
        print("✅ 问答系统初始化成功")
        
        # 步骤5: 选择运行模式
        mode = select_run_mode()
        
        if mode == "4":
            print("\n👋 感谢使用，再见！")
            return 0
        
        # 执行选定的模式
        if mode in ["1", "3"]:
            print(f"\n📝 开始自动填写尽职调查表...")
            print(f"   输入: {config.INPUT_DOC_PATH}")
            print(f"   输出: {config.OUTPUT_DOC_PATH}")
            
            if process_and_fill_document(qa_chain):
                print(f"\n✅ 自动填写完成！")
                print(f"   结果已保存至: '{config.OUTPUT_DOC_PATH}'")
            else:
                print(f"\n❌ 自动填写失败")
        
        if mode in ["2", "3"]:
            print("\n💬 进入交互式问答模式...")
            run_qa_interaction(qa_chain)
        
        print_banner()
        print("✨ 程序运行完成，感谢使用！")
        return 0
        
    except KeyboardInterrupt:
        print("\n\n⚠️  程序被用户中断")
        return 130
    except Exception as e:
        logger.error(f"程序发生未捕获的错误: {e}", exc_info=True)
        print(f"\n❌ 程序发生严重错误: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
