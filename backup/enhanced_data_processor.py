#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
增强版数据处理器 - 专门解决VPN连接问题
"""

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
import urllib3
from urllib3.exceptions import InsecureRequestWarning

from langchain_community.embeddings import DashScopeEmbeddings
from langchain.text_splitter import RecursiveCharacterTextSplitter
from langchain.schema import Document as LangchainDocument
from langchain_chroma import Chroma
from unstructured.partition.docx import partition_docx

import config

# 禁用SSL警告（如果需要）
urllib3.disable_warnings(InsecureRequestWarning)

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


class NetworkRetryHandler:
    """网络重试处理器"""
    
    def __init__(self, max_retries=5, base_delay=1, max_delay=60):
        self.max_retries = max_retries
        self.base_delay = base_delay
        self.max_delay = max_delay
    
    def exponential_backoff(self, attempt):
        """指数退避算法"""
        delay = min(self.base_delay * (2 ** attempt), self.max_delay)
        return delay
    
    def should_retry(self, exception):
        """判断是否应该重试"""
        retryable_errors = [
            requests.exceptions.ConnectionError,
            requests.exceptions.Timeout,
            requests.exceptions.ChunkedEncodingError,
            ConnectionResetError,
            OSError,
        ]
        
        return any(isinstance(exception, error_type) for error_type in retryable_errors)
    
    def retry_with_backoff(self, func, *args, **kwargs):
        """带退避的重试机制"""
        last_exception = None
        
        for attempt in range(self.max_retries):
            try:
                return func(*args, **kwargs)
            except Exception as e:
                last_exception = e
                
                if not self.should_retry(e):
                    logger.error(f"不可重试的错误: {e}")
                    raise e
                
                if attempt < self.max_retries - 1:
                    delay = self.exponential_backoff(attempt)
                    logger.warning(f"第{attempt + 1}次尝试失败: {e}")
                    logger.info(f"等待 {delay:.1f} 秒后重试...")
                    time.sleep(delay)
                else:
                    logger.error(f"所有重试尝试都失败了")
        
        raise last_exception


def create_robust_session():
    """创建具有重试机制的会话"""
    session = requests.Session()
    
    # 配置重试策略
    retry_strategy = Retry(
        total=3,
        backoff_factor=1,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["HEAD", "GET", "OPTIONS", "POST"]
    )
    
    adapter = HTTPAdapter(max_retries=retry_strategy)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    
    # 设置超时
    session.timeout = (10, 30)  # (连接超时, 读取超时)
    
    return session


def test_api_connection_enhanced():
    """增强版API连接测试"""
    retry_handler = NetworkRetryHandler(max_retries=3, base_delay=2)
    
    def _test_connection():
        try:
            api_key = os.getenv(config.API_KEY_NAME)
            if not api_key:
                logger.error("API密钥未设置")
                return False
            
            print("正在测试API连接...")
            
            # 创建嵌入模型
            embeddings_model = DashScopeEmbeddings(
                model=config.EMBEDDING_MODEL_NAME,
                dashscope_api_key=api_key
            )
            
            # 测试嵌入
            test_text = "测试连接"
            result = embeddings_model.embed_query(test_text)
            
            if result and len(result) > 0:
                print("✓ API连接测试成功")
                return True
            else:
                print("✗ API返回空结果")
                return False
                
        except Exception as e:
            logger.error(f"API连接测试失败: {e}")
            print(f"✗ API连接测试失败: {e}")
            raise e
    
    try:
        return retry_handler.retry_with_backoff(_test_connection)
    except Exception as e:
        print(f"\n❌ API连接测试最终失败: {e}")
        print("\n🔧 可能的解决方案:")
        print("1. 检查VPN连接状态")
        print("2. 尝试切换VPN服务器")
        print("3. 暂时关闭VPN测试")
        print("4. 检查API密钥是否正确")
        print("5. 检查网络防火墙设置")
        return False


def embed_documents_with_enhanced_retry(documents: List[LangchainDocument], 
                                      embeddings_model: Any, 
                                      max_retries: int = 5,
                                      batch_size: int = 3) -> List[LangchainDocument]:
    """增强版文档嵌入，带更好的重试机制"""
    retry_handler = NetworkRetryHandler(max_retries=max_retries, base_delay=1)
    embedded_docs = []
    
    for i in range(0, len(documents), batch_size):
        batch = documents[i:i+batch_size]
        
        def _embed_batch():
            try:
                texts = [doc.page_content for doc in batch]
                print(f"  正在嵌入第 {i+1}-{min(i+batch_size, len(documents))} 个文档...")
                
                embeddings = embeddings_model.embed_documents(texts)
                
                for doc, embedding in zip(batch, embeddings):
                    doc.metadata['embedding'] = embedding
                    embedded_docs.append(doc)
                
                return True
                
            except Exception as e:
                logger.error(f"嵌入批次失败: {e}")
                raise e
        
        try:
            retry_handler.retry_with_backoff(_embed_batch)
            time.sleep(1)  # 批次间延迟
        except Exception as e:
            logger.error(f"批次 {i}-{i+batch_size} 最终失败，跳过")
            continue
    
    return embedded_docs


def process_training_data_enhanced() -> bool:
    """增强版训练数据处理"""
    try:
        print("🚀 启动增强版数据处理...")
        
        # 测试API连接
        if not test_api_connection_enhanced():
            print("\n❌ API连接测试失败")
            return False
        
        # 创建目录
        if not os.path.exists(config.TRAINING_DATA_DIR):
            os.makedirs(config.TRAINING_DATA_DIR)
            print(f"创建了目录: '{config.TRAINING_DATA_DIR}'")
            return False
        
        # 初始化向量数据库
        if not os.path.exists(config.DB_DIRECTORY):
            print(f"正在初始化新的向量数据库于: {config.DB_DIRECTORY}")
            
            retry_handler = NetworkRetryHandler(max_retries=3, base_delay=2)
            
            def _init_db():
                embeddings_model = DashScopeEmbeddings(
                    model=config.EMBEDDING_MODEL_NAME,
                    dashscope_api_key=os.getenv(config.API_KEY_NAME)
                )
                Chroma(
                    persist_directory=config.DB_DIRECTORY,
                    embedding_function=embeddings_model,
                    collection_name=config.COLLECTION_NAME
                )
            
            try:
                retry_handler.retry_with_backoff(_init_db)
            except Exception as e:
                logger.error(f"初始化数据库失败: {e}")
                return False
        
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
                # 这里可以调用原来的 prepare_and_store_documents 函数
                # 但使用增强版的嵌入函数
                doc_count = prepare_and_store_documents_enhanced(file_path)
                if doc_count > 0:
                    success_count += 1
                    total_docs += doc_count
                    
                time.sleep(2)  # 文件间延迟
                
            except Exception as e:
                logger.error(f"处理文件 {file_path} 失败: {e}")
        
        print(f"\n处理完成！")
        print(f"成功处理 {success_count}/{len(all_files)} 个文件")
        print(f"共存储 {total_docs} 个文档片段")
        
        return success_count > 0
        
    except Exception as e:
        logger.error(f"处理训练数据时发生错误: {e}")
        return False


def prepare_and_store_documents_enhanced(doc_path: str) -> int:
    """增强版文档处理和存储"""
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
        
        # 这里可以复用原来的文档处理逻辑
        # 但使用增强版的嵌入函数
        documents = []
        
        # 处理Excel文件
        if doc_path.endswith(('.xlsx', '.xls')):
            # Excel处理逻辑（简化版）
            try:
                df = pd.read_excel(doc_path, sheet_name=0)
                if not df.empty:
                    text = f"Excel文件内容: {df.to_string()[:1000]}"
                    doc = LangchainDocument(
                        page_content=text,
                        metadata={"source": file_name, "type": "excel"}
                    )
                    documents.append(doc)
            except Exception as e:
                logger.error(f"处理Excel文件失败: {e}")
        
        # 处理Word文档
        elif doc_path.endswith('.docx'):
            try:
                elements = partition_docx(filename=doc_path, strategy="fast")
                full_text = "\n\n".join([str(el) for el in elements if str(el).strip()])
                
                if full_text.strip():
                    text_splitter = RecursiveCharacterTextSplitter(
                        chunk_size=config.TEXT_CHUNK_SIZE,
                        chunk_overlap=config.TEXT_CHUNK_OVERLAP
                    )
                    chunks = text_splitter.create_documents([full_text[:5000]])
                    
                    for i, chunk in enumerate(chunks[:10]):  # 限制数量
                        chunk.metadata = {
                            "source": file_name,
                            "type": "word",
                            "chunk": i
                        }
                        documents.append(chunk)
            except Exception as e:
                logger.error(f"处理Word文档失败: {e}")
        
        if not documents:
            print(f"警告：未能从 '{doc_path}' 提取任何内容")
            return 0
        
        print(f"  生成了 {len(documents)} 个文档片段")
        
        # 使用增强版嵌入
        try:
            embedded_docs = embed_documents_with_enhanced_retry(documents, embeddings_model)
            
            # 存储到向量数据库
            vector_db = Chroma(
                persist_directory=config.DB_DIRECTORY,
                embedding_function=embeddings_model,
                collection_name=config.COLLECTION_NAME
            )
            
            vector_db.add_documents(embedded_docs)
            print(f"✓ 成功存储 {len(embedded_docs)} 个文档片段")
            return len(embedded_docs)
            
        except Exception as e:
            logger.error(f"存储文档失败: {e}")
            return 0
        
    except Exception as e:
        logger.error(f"处理文档 {doc_path} 时发生错误: {e}")
        return 0


if __name__ == "__main__":
    from dotenv import load_dotenv
    load_dotenv()
    
    # 测试增强版处理
    success = process_training_data_enhanced()
    if success:
        print("\n✓ 增强版数据处理成功完成")
    else:
        print("\n✗ 增强版数据处理失败")

