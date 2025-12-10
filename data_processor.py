# data_processor_enhanced.py - 增强版，解决连接和API调用问题

import os
import pandas as pd
import json
import time
from datetime import datetime
import logging
from typing import List, Dict, Any, Optional
import requests
from requests.adapters import HTTPAdapter
from requests.packages.urllib3.util.retry import Retry

from langchain_community.embeddings import DashScopeEmbeddings
from langchain.text_splitter import RecursiveCharacterTextSplitter
from langchain.schema import Document as LangchainDocument
from langchain_chroma import Chroma
from unstructured.partition.docx import partition_docx

import config

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


def test_api_connection():
    """测试API连接是否正常"""
    try:
        api_key = os.getenv(config.API_KEY_NAME)
        if not api_key:
            logger.error("API密钥未设置")
            return False
        
        # 测试嵌入API
        print("正在测试API连接...")
        embeddings_model = DashScopeEmbeddings(
            model=config.EMBEDDING_MODEL_NAME,
            dashscope_api_key=api_key
        )
        
        # 尝试嵌入一个简单的测试文本
        test_text = "测试连接"
        try:
            result = embeddings_model.embed_query(test_text)
            print("✓ API连接测试成功")
            return True
        except Exception as e:
            logger.error(f"API连接测试失败: {e}")
            print(f"✗ API连接测试失败: {e}")
            return False
            
    except Exception as e:
        logger.error(f"测试API连接时出错: {e}")
        return False


def datetime_handler(obj):
    """处理datetime对象的JSON序列化"""
    if isinstance(obj, (datetime, pd.Timestamp)):
        return obj.isoformat()
    raise TypeError(f"Object of type {type(obj)} is not JSON serializable")


def convert_excel_to_structured_text(df: pd.DataFrame, sheet_name: str, file_name: str = "") -> List[str]:
    """将DataFrame转换为结构化的文本块"""
    structured_texts = []
    
    # 处理datetime列
    df_processed = df.copy()
    for col in df_processed.columns:
        if df_processed[col].dtype in ['datetime64[ns]', 'object']:
            if df_processed[col].apply(lambda x: isinstance(x, (datetime, pd.Timestamp))).any():
                df_processed[col] = df_processed[col].apply(
                    lambda x: x.isoformat() if isinstance(x, (datetime, pd.Timestamp)) else x
                )
    
    # 1. 表格概览（保持较短）
    table_summary = f"""数据来源: {file_name}
工作表: {sheet_name}
总行数: {len(df_processed)}
总列数: {len(df_processed.columns)}
列名: {', '.join(df_processed.columns.tolist()[:10])}"""  # 限制列名数量
    
    structured_texts.append(table_summary)
    
    # 2. 行数据（限制数量和长度）
    max_rows = min(config.MAX_EXCEL_ROWS, len(df_processed))
    for idx, row in df_processed.head(max_rows).iterrows():
        row_text = f"工作表[{sheet_name}]第{idx+1}行:\n"
        row_items = []
        for col, value in row.items():
            if pd.notna(value) and str(value).strip():
                # 限制每个值的长度
                value_str = str(value)[:100]  
                row_items.append(f"{col}: {value_str}")
        
        if len(row_items) > 0:
            row_text += ", ".join(row_items[:10])  # 限制每行显示的字段数
            structured_texts.append(row_text)
    
    # 3. 列统计（简化）
    for col in df_processed.columns[:20]:  # 限制处理的列数
        col_data = df_processed[col].dropna()
        if len(col_data) > 0:
            col_summary = f"列[{col}]: "
            if pd.api.types.is_numeric_dtype(col_data):
                col_summary += f"范围[{col_data.min():.2f}-{col_data.max():.2f}], 均值{col_data.mean():.2f}"
            else:
                unique_count = col_data.nunique()
                col_summary += f"唯一值{unique_count}个"
            structured_texts.append(col_summary)
    
    return structured_texts


def extract_key_info_from_docx(doc_path: str) -> List[str]:
    """从Word文档中提取关键信息并分段"""
    try:
        elements = partition_docx(filename=doc_path, strategy="fast")
        sections = {}
        current_section = "概述"
        
        section_keywords = ['基本情况', '股权结构', '投资策略', '风险控制', '历史业绩', 
                          '管理团队', '投资流程', '合规情况', '财务状况']
        
        for element in elements:
            text = str(element).strip()
            if not text or len(text) < config.MIN_TEXT_LENGTH:  # 跳过太短的文本
                continue
            
            # 限制单个元素的长度
            text = text[:2000]
            
            # 检查是否是新章节
            if any(keyword in text for keyword in section_keywords):
                current_section = text[:config.MAX_SECTION_LENGTH]  # 限制章节标题长度
                sections[current_section] = []
            else:
                if current_section not in sections:
                    sections[current_section] = []
                sections[current_section].append(text)
        
        # 构建结构化文档
        structured_docs = []
        for section_name, contents in sections.items():
            if contents:
                # 限制每个section的内容量
                section_content = '\n'.join(contents[:20])  # 最多20个段落
                section_text = f"【{section_name}】\n{section_content[:config.MAX_SECTION_CONTENT]}"  # 限制总长度
                structured_docs.append(section_text)
        
        return structured_docs
        
    except Exception as e:
        logger.error(f"提取Word文档信息时出错: {e}")
        return []


def embed_documents_with_retry(documents: List[LangchainDocument], 
                              embeddings_model: Any, 
                              max_retries: int = 3,
                              batch_size: int = config.BATCH_SIZE) -> List[LangchainDocument]:
    """带重试机制的文档嵌入"""
    embedded_docs = []
    
    for i in range(0, len(documents), batch_size):
        batch = documents[i:i+batch_size]
        retry_count = 0
        
        while retry_count < max_retries:
            try:
                # 提取文本内容
                texts = [doc.page_content for doc in batch]
                
                # 生成嵌入
                print(f"  正在嵌入第 {i+1}-{min(i+batch_size, len(documents))} 个文档...")
                embeddings = embeddings_model.embed_documents(texts)
                
                # 将嵌入添加到文档
                for doc, embedding in zip(batch, embeddings):
                    doc.metadata['embedding'] = embedding
                    embedded_docs.append(doc)
                
                # 成功后跳出重试循环
                break
                
            except Exception as e:
                retry_count += 1
                if retry_count >= max_retries:
                    logger.error(f"嵌入批次 {i}-{i+batch_size} 失败（已重试{max_retries}次）: {e}")
                    # 跳过这批文档
                    break
                else:
                    wait_time = 2 ** retry_count  # 指数退避
                    logger.warning(f"嵌入失败，{wait_time}秒后重试... (第{retry_count}次)")
                    time.sleep(wait_time)
        
        # 添加延迟以避免请求过快
        time.sleep(0.5)
    
    return embedded_docs


def prepare_and_store_documents(doc_path: str) -> int:
    """从文档中提取文本，创建嵌入并存储到ChromaDB"""
    try:
        file_name = os.path.basename(doc_path)
        print(f"\n--- 正在处理文件: '{file_name}' ---")
        
        # 初始化嵌入模型
        api_key = os.getenv(config.API_KEY_NAME)
        if not api_key:
            logger.error("API密钥未设置")
            return 0
            
        embeddings_model = DashScopeEmbeddings(
            model=config.EMBEDDING_MODEL_NAME,
            dashscope_api_key=api_key
        )
        
        documents = []
        
        # 处理Excel文件
        if doc_path.endswith(('.xlsx', '.xls')):
            excel_file = pd.ExcelFile(doc_path)
            sheet_names = excel_file.sheet_names
            print(f"发现 {len(sheet_names)} 个工作表: {', '.join(sheet_names)}")
            
            for sheet_name in sheet_names[:config.MAX_EXCEL_SHEETS]:  # 限制处理的工作表数量
                print(f"  处理工作表: {sheet_name}")
                try:
                    df = pd.read_excel(doc_path, sheet_name=sheet_name)
                    if df.empty:
                        continue
                    
                    structured_texts = convert_excel_to_structured_text(df, sheet_name, file_name)
                    
                    for i, text in enumerate(structured_texts[:config.MAX_EXCEL_DOCS]):  # 限制每个表的文档数
                        if text and len(text.strip()) > config.MIN_CONTENT_LENGTH and len(text) < config.MAX_CONTENT_LENGTH:  # 添加长度限制
                            doc = LangchainDocument(
                                page_content=text,
                                metadata={
                                    "source": file_name,
                                    "sheet": sheet_name,
                                    "type": "excel",
                                    "index": i
                                }
                            )
                            documents.append(doc)
                            
                except Exception as e:
                    logger.error(f"处理工作表 {sheet_name} 时出错: {e}")
                    continue
        
        # 处理Word文档
        elif doc_path.endswith('.docx'):
            print(f"  提取Word文档内容...")
            # 强制使用分块策略，跳过结构化提取
            use_structured_extraction = False  # 设置为False强制使用分块策略
            
            if use_structured_extraction:
                structured_docs = extract_key_info_from_docx(doc_path)
                
                if structured_docs:
                    for i, text in enumerate(structured_docs[:config.MAX_EXCEL_DOCS]):  # 限制文档数
                        if text and len(text.strip()) > config.MIN_CONTENT_LENGTH and len(text) < config.MAX_CONTENT_LENGTH:
                            doc = LangchainDocument(
                                page_content=text,
                                metadata={
                                    "source": file_name,
                                    "type": "word",
                                    "section": i
                                }
                            )
                            documents.append(doc)
            else:
                # 使用分块策略
                print(f"  使用分块策略处理文档...")
                elements = partition_docx(filename=doc_path, strategy="fast")
                full_text = "\n\n".join([str(el) for el in elements if str(el).strip()])
                
                if full_text.strip():
                    text_splitter = RecursiveCharacterTextSplitter(
                        chunk_size=config.TEXT_CHUNK_SIZE,
                        chunk_overlap=config.TEXT_CHUNK_OVERLAP,
                        separators=config.TEXT_SEPARATORS
                    )
                    chunks = text_splitter.create_documents([full_text[:config.MAX_TEXT_LENGTH]])  # 限制总文本长度
                    
                    for i, chunk in enumerate(chunks[:config.MAX_CHUNK_COUNT]):  # 限制chunk数量
                        chunk.metadata = {
                            "source": file_name,
                            "type": "word",
                            "chunk": i
                        }
                        documents.append(chunk)
        
        if not documents:
            print(f"警告：未能从 '{doc_path}' 提取任何内容")
            return 0
        
        print(f"  生成了 {len(documents)} 个文档片段")
        
        # 过滤和验证文档
        valid_documents = []
        for doc in documents:
            content = doc.page_content.strip()
            if content and config.MIN_CONTENT_LENGTH < len(content) < config.MAX_CONTENT_LENGTH:  # 严格的长度限制
                valid_documents.append(doc)
        
        if len(valid_documents) < len(documents):
            print(f"  已过滤 {len(documents) - len(valid_documents)} 个无效文档")
        
        if not valid_documents:
            print(f"警告：没有有效的文档片段")
            return 0
        
        print(f"  准备存储 {len(valid_documents)} 个有效文档")
        
        # 存储到向量数据库（使用更小的批次）
        try:
            vector_db = Chroma(
                persist_directory=config.DB_DIRECTORY,
                embedding_function=embeddings_model,
                collection_name=config.COLLECTION_NAME
            )
            
            # 分批添加，每批config.BATCH_SIZE个文档
            batch_size = config.BATCH_SIZE
            success_count = 0
            
            for i in range(0, len(valid_documents), batch_size):
                batch = valid_documents[i:i+batch_size]
                try:
                    vector_db.add_documents(batch)
                    success_count += len(batch)
                    print(f"  已存储 {success_count}/{len(valid_documents)} 个文档")
                    time.sleep(config.BATCH_DELAY)  # 添加延迟
                except Exception as e:
                    logger.error(f"存储批次 {i}-{i+batch_size} 失败: {e}")
                    # 尝试逐个添加
                    for doc in batch:
                        try:
                            vector_db.add_documents([doc])
                            success_count += 1
                            time.sleep(config.SINGLE_DOC_DELAY)
                        except Exception as e2:
                            logger.error(f"单个文档存储失败: {e2}")
            
            if success_count > 0:
                print(f"✓ 成功存储 {success_count} 个文档片段")
                return success_count
            else:
                print(f"✗ 未能存储任何文档")
                return 0
                
        except Exception as e:
            logger.error(f"存储到向量数据库时出错: {e}")
            return 0
        
    except Exception as e:
        logger.error(f"处理文档 {doc_path} 时发生错误: {e}")
        return 0


def process_training_data() -> bool:
    """处理 training_data 目录下的所有文件"""
    try:
        # 首先测试API连接
        if not test_api_connection():
            print("\n✗ API连接测试失败，请检查：")
            print("1. API密钥是否正确")
            print("2. 网络连接是否正常")
            print("3. DashScope服务是否可用")
            return False
        
        # 创建目录
        if not os.path.exists(config.TRAINING_DATA_DIR):
            os.makedirs(config.TRAINING_DATA_DIR)
            print(f"创建了目录: '{config.TRAINING_DATA_DIR}'")
            return False
        
        # 初始化向量数据库
        if not os.path.exists(config.DB_DIRECTORY):
            print(f"正在初始化新的向量数据库于: {config.DB_DIRECTORY}")
            embeddings_model = DashScopeEmbeddings(
                model=config.EMBEDDING_MODEL_NAME,
                dashscope_api_key=os.getenv(config.API_KEY_NAME)
            )
            Chroma(
                persist_directory=config.DB_DIRECTORY,
                embedding_function=embeddings_model,
                collection_name=config.COLLECTION_NAME
            )
        
        # 查找文件
        supported_extensions = ('.xlsx', '.xls', '.docx')
        all_files = [
            os.path.join(root, file)
            for root, _, files in os.walk(config.TRAINING_DATA_DIR)
            for file in files
            if file.endswith(supported_extensions) and not file.startswith('~$')
        ]
        
        if not all_files:
            print(f"警告：未找到支持的文件")
            return False
        
        print(f"\n发现 {len(all_files)} 个文件需要处理:")
        for file in all_files:
            print(f"  - {os.path.basename(file)}")
        
        print("\n开始处理文件...")
        
        success_count = 0
        total_docs = 0
        
        for file_path in all_files:
            try:
                doc_count = prepare_and_store_documents(file_path)
                if doc_count > 0:
                    success_count += 1
                    total_docs += doc_count
                    
                # 处理完每个文件后暂停一下
                time.sleep(1)
                
            except Exception as e:
                logger.error(f"处理文件 {file_path} 失败: {e}")
        
        print(f"\n处理完成！")
        print(f"成功处理 {success_count}/{len(all_files)} 个文件")
        print(f"共存储 {total_docs} 个文档片段")
        
        return success_count > 0
        
    except Exception as e:
        logger.error(f"处理训练数据时发生错误: {e}")
        return False


# 如果直接运行此文件
if __name__ == "__main__":
    from dotenv import load_dotenv
    load_dotenv()
    
    # 测试处理训练数据
    success = process_training_data()
    if success:
        print("\n✓ 数据处理成功完成")
    else:
        print("\n✗ 数据处理失败")