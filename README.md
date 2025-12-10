# 私募管理人尽职调查智能填表系统

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10+-blue.svg" alt="Python Version">
  <img src="https://img.shields.io/badge/LangChain-latest-green.svg" alt="LangChain">
  <img src="https://img.shields.io/badge/Model-Qwen-orange.svg" alt="Qwen Model">
  <img src="https://img.shields.io/badge/License-MIT-yellow.svg" alt="License">
</p>

基于 RAG（检索增强生成）技术的智能尽职调查文档自动填写系统，使用阿里云通义千问（Qwen）大模型，可自动从训练数据中提取信息并填写尽职调查问卷。

## ✨ 功能特点

- 🤖 **自动填写尽职调查表**：智能识别 Word 文档中的问题字段，自动从知识库检索答案并填写
- 💬 **交互式问答**：支持实时交互问答，快速查询私募管理人相关信息
- 📊 **智能表格生成**：自动识别需要表格展示的信息，在 Word 文档中创建格式化表格
- 📝 **中文公文格式化**：自动应用中文公文/报告风格排版（仿宋字体、标准页边距等）
- 🔍 **向量检索**：基于 ChromaDB 的高效向量相似度检索，支持 MMR 多样性检索
- 📁 **多格式支持**：支持 Excel (.xlsx/.xls) 和 Word (.docx) 格式的训练数据

## 🏗️ 系统架构

```
┌─────────────────────────────────────────────────────────────┐
│                         用户界面                             │
│              (自动填表 / 交互式问答 / CLI)                    │
└─────────────────────────┬───────────────────────────────────┘
                          │
┌─────────────────────────▼───────────────────────────────────┐
│                      QA.py (主程序)                          │
│         环境初始化 / 模式选择 / 流程控制                       │
└─────────────────────────┬───────────────────────────────────┘
                          │
          ┌───────────────┼───────────────┐
          ▼               ▼               ▼
┌─────────────────┐ ┌─────────────┐ ┌──────────────────┐
│ data_processor  │ │  qa_system  │ │  doc_processor   │
│   数据处理器     │ │  问答系统    │ │   文档处理器      │
│ • Excel解析     │ │ • RAG链构建  │ │ • 问题提取       │
│ • Word解析     │ │ • 检索增强   │ │ • 答案填充       │
│ • 向量化存储    │ │ • LLM调用   │ │ • 表格生成       │
└────────┬────────┘ └──────┬──────┘ └────────┬─────────┘
         │                 │                  │
         ▼                 ▼                  ▼
┌─────────────────────────────────────────────────────────────┐
│                     ChromaDB 向量数据库                      │
│                   (text-embedding-v4 嵌入)                   │
└─────────────────────────────────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────┐
│                   阿里云 DashScope API                       │
│            • qwen-max-latest (LLM)                          │
│            • text-embedding-v4 (Embedding)                  │
└─────────────────────────────────────────────────────────────┘
```

## 📦 安装

### 环境要求

- Python 3.10+
- 阿里云 DashScope API 密钥

### 安装步骤

1. **克隆项目**
```bash
git clone <repository-url>
cd "Due Diligence System"
```

2. **创建虚拟环境**
```bash
python -m venv venv
source venv/bin/activate  # Linux/macOS
# 或
.\venv\Scripts\activate   # Windows
```

3. **安装依赖**
```bash
pip install langchain langchain-openai langchain-community langchain-chroma
pip install chromadb dashscope
pip install python-docx pandas openpyxl tabulate
pip install unstructured python-dotenv
```

4. **配置 API 密钥**

创建 `.env` 文件：
```env
DASHSCOPE_API_KEY=sk-你的阿里云API密钥
```

## 🚀 快速开始

### 1. 准备训练数据

将私募管理人相关资料放入 `training_data/` 目录：
- 支持 Excel 文件 (.xlsx, .xls)
- 支持 Word 文件 (.docx)

### 2. 准备问卷模板

将需要填写的尽职调查问卷保存为 `questions_input.docx`

### 3. 运行系统

```bash
python QA.py
```

系统将引导你：
1. 检查 API 连接
2. 构建/加载向量数据库
3. 选择运行模式：
   - **模式1**: 自动填写尽职调查表
   - **模式2**: 交互式问答
   - **模式3**: 两者都运行

## 📁 项目结构

```
Due Diligence System/
├── QA.py                      # 主程序入口
├── config.py                  # 配置文件
├── qa_system.py               # RAG问答系统核心
├── data_processor.py          # 数据处理和向量化
├── doc_processor.py           # 文档问题提取和填写
├── word_formatter.py          # Word格式化引擎
├── optimized_output_formatter.py  # 输出格式优化
├── advanced_table_formatter.py    # 高级表格格式化
├── questions_input.docx       # 输入问卷模板
├── training_data/             # 训练数据目录
│   └── *.xlsx, *.docx         # 私募管理人资料
├── chroma_data_qwen/          # ChromaDB向量数据库
└── .env                       # 环境变量配置
```

## ⚙️ 配置说明

主要配置项在 `config.py` 中：

| 配置项 | 默认值 | 说明 |
|--------|--------|------|
| `LLM_MODEL_NAME` | qwen-max-latest | 通义千问模型版本 |
| `EMBEDDING_MODEL_NAME` | text-embedding-v4 | 嵌入模型 |
| `LLM_TEMPERATURE` | 0.0 | 生成温度（0=确定性） |
| `RETRIEVER_SEARCH_K` | 8 | 检索返回文档数 |
| `CHUNK_SIZE` | 800 | 文本分块大小 |
| `CHUNK_OVERLAP` | 200 | 分块重叠大小 |

## 📊 支持的字段类型

系统智能识别以下类型的字段：

**基本信息类**
- 公司名称、法定代表人、统一社会信用代码
- 成立日期、注册资本、实缴资本
- 注册地、办公地址、经营范围

**结构化信息类**（自动生成表格）
- 股东信息、股权结构、持股比例
- 基金产品列表、管理规模
- 管理团队、投资人员
- 财务数据、历史业绩

## 🎨 输出格式

- **文本填充**：自动填入单元格，使用仿宋字体
- **表格生成**：自动创建 Word 表格，表头加粗居中
- **公文格式**：A4 纸张、标准页边距、1.5 倍行距

## 🔧 高级用法

### 单独运行数据处理

```bash
python data_processor.py
```

### 单独格式化文档

```bash
python word_formatter.py input.docx output.docx
```

### 测试表格格式化器

```bash
python advanced_table_formatter.py
```

## 🐛 故障排除

**API 连接失败**
- 检查 `.env` 文件中的 API 密钥是否正确
- 确认网络可以访问 `dashscope.aliyuncs.com`

**向量数据库错误**
- 尝试删除 `chroma_data_qwen/` 目录重新构建

**文档处理失败**
- 确保 Word 文档未被其他程序打开
- 检查文档格式是否正确（.docx 格式）

## 📝 许可证

MIT License

## 🤝 贡献

欢迎提交 Issue 和 Pull Request！

---

<p align="center">
  <i>基于阿里云通义千问大模型 & LangChain 框架构建</i>
</p>

