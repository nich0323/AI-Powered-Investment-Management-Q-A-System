# ============== config.py ==============
# config.py (优化版本)

import os
from pathlib import Path

# --- API 和模型配置 ---
# 阿里云 DashScope API 密钥的环境变量名称
API_KEY_NAME = "DASHSCOPE_API_KEY"


# --- 阿里云通义千问 (Qwen) 模型配置 ---
LLM_MODEL_NAME = "qwen-max-latest"
EMBEDDING_MODEL_NAME = "text-embedding-v4"


# DashScope 提供的 OpenAI 兼容模式 API 端点
DASHSCOPE_BASE_URL = "https://dashscope.aliyuncs.com/compatible-mode/v1"

# --- LLM 参数配置 ---
LLM_TEMPERATURE = 0.0
LLM_MAX_TOKENS = 4096

# --- 数据库和文件配置 ---
DB_DIRECTORY = "./chroma_data_qwen"
COLLECTION_NAME = "rag_qwen_collection"

TRAINING_DATA_DIR = "training_data"
INPUT_DOC_PATH = "questions_input.docx"
OUTPUT_DOC_PATH = "answers_output_qwen.docx"

# --- 检索配置 ---
RETRIEVER_SEARCH_K = 8
CHUNK_SIZE = 800
CHUNK_OVERLAP = 200

# --- 文档处理配置 ---
# 文本分块参数
TEXT_CHUNK_SIZE = 800
TEXT_CHUNK_OVERLAP = 200
MAX_TEXT_LENGTH = 500000  # 最大文本长度限制
MAX_CHUNK_COUNT = 10000   # 最大chunk数量限制

# 文档过滤参数
MIN_CONTENT_LENGTH = 10   # 最小内容长度
MAX_CONTENT_LENGTH = 5000 # 最大内容长度
MIN_TEXT_LENGTH = 5       # 最小文本长度

# Excel处理参数
MAX_EXCEL_ROWS = 50       # Excel最大处理行数
MAX_EXCEL_SHEETS = 5      # Excel最大处理工作表数
MAX_EXCEL_DOCS = 50       # 每个Excel表最大文档数
MAX_SECTION_LENGTH = 50   # 章节标题最大长度
MAX_SECTION_CONTENT = 5000 # 章节内容最大长度

# 批处理参数
BATCH_SIZE = 5            # 批处理大小
BATCH_DELAY = 0.5         # 批处理延迟(秒)
SINGLE_DOC_DELAY = 0.2    # 单个文档延迟(秒)

# 文本分隔符
TEXT_SEPARATORS = ["\n\n", "\n", "。", "；", "，", " ", ""]