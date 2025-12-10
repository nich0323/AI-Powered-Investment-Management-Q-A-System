# ============== qa_system.py ==============
# qa_system.py (优化版本)

import os
import json
import logging
from typing import Optional, Dict, Any

from langchain_openai import ChatOpenAI
from langchain_community.embeddings import DashScopeEmbeddings
from langchain_chroma import Chroma
from langchain.prompts import ChatPromptTemplate
from langchain.chains.combine_documents import create_stuff_documents_chain
from langchain.chains.retrieval import create_retrieval_chain
from tabulate import tabulate

import config

logger = logging.getLogger(__name__)


def format_table_from_json(json_str: str) -> str:
    """如果输入是JSON表格字符串，则格式化为美观的文本表格。"""
    try:
        # 清理JSON字符串
        json_str = json_str.replace("```json", "").replace("```", "").strip()
        data = json.loads(json_str)
        
        if not isinstance(data, dict):
            return "输入JSON不是有效的字典结构"
        
        table_name = data.get("table_name", "未命名表格")
        columns = data.get("columns", [])
        raw_rows = data.get("data", [])
        
        if not columns:
            return "JSON数据中缺少列信息"
        
        if not raw_rows:
            return f"{table_name}:\n表格内容为空"
        
        # 处理行数据
        processed_rows = []
        for row_dict in raw_rows:
            row = [str(row_dict.get(col_name, '')) for col_name in columns]
            processed_rows.append(row)
        
        # 生成表格
        table = tabulate(
            processed_rows,
            headers=columns,
            tablefmt="grid",
            showindex=False
        )
        
        return f"\n{table_name}:\n{table}"
        
    except json.JSONDecodeError:
        return json_str
    except Exception as e:
        logger.error(f"表格格式化错误: {e}")
        return json_str


def setup_qa_chain() -> Optional[Any]:
    """设置并返回一个完整的RAG问答链。"""
    try:
        # 检查API密钥
        api_key = os.getenv(config.API_KEY_NAME)
        if not api_key:
            logger.error(f"未找到API密钥: {config.API_KEY_NAME}")
            return None
        
        # 设置OpenAI兼容模式的基础URL
        os.environ["OPENAI_API_BASE"] = config.DASHSCOPE_BASE_URL
        os.environ["OPENAI_API_KEY"] = api_key  # 同时设置OPENAI_API_KEY
        
        # 初始化嵌入模型
        embeddings_model = DashScopeEmbeddings(
            model=config.EMBEDDING_MODEL_NAME,
            dashscope_api_key=api_key
        )
        
        # 加载向量数据库
        vector_db = Chroma(
            persist_directory=config.DB_DIRECTORY,
            embedding_function=embeddings_model,
            collection_name=config.COLLECTION_NAME
        )
        
        # 创建检索器
        retriever = vector_db.as_retriever(
            search_type="mmr",  # 从 "similarity" 修改为 "mmr"
            search_kwargs={"k": config.RETRIEVER_SEARCH_K, "fetch_k": 20} # fetch_k是获取的候选文档数
        )
        # 优化的提示词模板
        template = """你是一位专业的资产管理领域专家，负责回答关于企业和资产管理的各类问题。

任务要求:
1. 严格依据上下文作答，避免编造；缺失时答"暂无相关信息"。
2. 优先用简洁自然语言回答；只有在多条记录/结构化信息更清晰时，才额外提供表格JSON。
3. 输出规则（禁止Markdown/代码块/解释/前后缀）：
   - 单一信息字段：输出纯文本答案。
   - 多条记录/列表字段：先给一句简洁文本概述；若需要表格，追加一段 JSON（可选），格式固定为:
     {{ "table_name": "可选表名", "columns": ["列1","列2",...], "data": [ {{ "列1": "值11", "列2": "值12" }}, {{ "列1": "值21", "列2": "值22" }} ] }}
   - 不要输出 Markdown 表格，不要输出代码块符号```，不要额外说明文字。
4. 数值和金额保持原始格式。

输出示例:
- 单一信息: 北京某某投资管理有限公司
- 多条记录（文本+可选表格JSON）:
  股东A持股60%，出资1000万；股东B持股40%，出资667万
  {{ "columns":["股东","持股比例","出资"],"data":[{{"股东":"股东A","持股比例":"60%","出资":"1000万"}},{{"股东":"股东B","持股比例":"40%","出资":"667万"}}] }}

上下文信息:
{context}

问题: {input}

回答:"""
        
        prompt = ChatPromptTemplate.from_template(template)
        
        # 初始化LLM（通过OpenAI兼容模式）
        llm = ChatOpenAI(
            model=config.LLM_MODEL_NAME,
            temperature=config.LLM_TEMPERATURE,
            max_tokens=config.LLM_MAX_TOKENS,
            openai_api_key=api_key,
            base_url=config.DASHSCOPE_BASE_URL  # 显式设置base_url
        )
        
        # 创建问答链
        qa_chain = create_stuff_documents_chain(llm=llm, prompt=prompt)
        rag_chain = create_retrieval_chain(
            retriever=retriever,
            combine_docs_chain=qa_chain
        )
        
        print("✓ 问答链设置成功")
        return rag_chain
        
    except Exception as e:
        logger.error(f"设置问答链时发生错误: {e}", exc_info=True)
        return None


def run_qa_interaction(qa_chain: Any) -> None:
    """运行交互式问答循环。"""
    print("\n" + "="*25 + " 交互式问答 " + "="*25)
    print("提示: 输入 'quit' 或 'exit' 即可退出")
    print("     输入 'clear' 清屏")
    
    while True:
        try:
            question = input("\n请输入您的问题: ").strip()
            
            if question.lower() in ['quit', 'exit', 'q']:
                print("感谢使用，再见！")
                break
            
            if question.lower() == 'clear':
                os.system('cls' if os.name == 'nt' else 'clear')
                continue
            
            if not question:
                continue
            
            print("正在思考...")
            
            # 调用问答链
            response = qa_chain.invoke({"input": question})
            answer = response.get("answer", "未能生成回答")
            
            # 格式化答案
            formatted_answer = format_table_from_json(answer)
            
            print("\n" + "="*50)
            print("回答:")
            print(formatted_answer)
            print("="*50)
            
            # 显示检索到的文档来源（可选）
            if "context" in response:
                sources = set()
                for doc in response.get("context", []):
                    if hasattr(doc, 'metadata'):
                        source = doc.metadata.get('source', 'Unknown')
                        sources.add(source)
                
                if sources:
                    print(f"\n数据来源: {', '.join(sources)}")
            
        except KeyboardInterrupt:
            print("\n\n程序被用户中断")
            break
        except Exception as e:
            logger.error(f"处理问题时出错: {e}")
            print(f"抱歉，处理您的问题时出现错误: {e}")

