from langchain.chat_models import init_chat_model
from langchain_tavily import TavilySearch
from langchain.agents import create_agent
from langchain_core.tools import tool
from langchain_core.documents import Document
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_openai import OpenAIEmbeddings
from src.jenkins_auto_review import *
import os
import pandas as pd
from pathlib import Path
import re
from difflib import SequenceMatcher

# 1.加载环境变量
from dotenv import load_dotenv
load_dotenv()

class ExcelKnowledgeBase:
    def __init__(self, *, index_dir: str | None = None):
        # 初始化嵌入模型 (使用开源中文模型，也可以换成 OpenAIEmbeddings)
        self.embeddings = OpenAIEmbeddings(
                                    model="text-embedding-v3",
                                    base_url=os.getenv("DASHSCOPE_BASE_URL"),
                                    api_key=os.getenv("DASHSCOPE_API_KEY"),
                                    # DashScope OpenAI-compat embeddings 不接受 token 数组输入；
                                    # 关闭长度检查可以确保始终传入 str/list[str]
                                    check_embedding_ctx_length=False,
                                    # DashScope embeddings 对 input 列表长度有上限（常见为 <=10）
                                    chunk_size=10,
                                    timeout=60,
                                    max_retries=6)
        # Windows 环境经常缺 `faiss`/`chromadb` 依赖。
        # 为了避免安装依赖，这里采用轻量检索：构建 chunks 列表 + 关键词/相似度 TopK。
        self._rows: list[tuple[str, dict]] | None = None
        self._source_fingerprint: str | None = None
        self.index_dir = Path(index_dir or Path(__file__).parent / ".kb_cache").resolve()
        

    @staticmethod
    def _cell_to_str(v) -> str:
        # pandas 里空值可能是 NaN(float) / NaT 等；join 之前必须转成 str
        try:
            if pd.isna(v):
                return ""
        except Exception:
            pass
        s = str(v)
        if s.lower() in {"nan", "none", "nat"}:
            return ""
        return s.strip()


    def load_excel_to_docs(self, file_path: str) -> list[Document]:
        """读取 Excel【所有工作表】，逐行转成 Document；对 NaN/float 做安全处理"""
        print(f"正在读取 Excel（全部工作表）: {file_path} ...")
        
        xl_file = pd.ExcelFile(file_path)
        all_sheets = xl_file.sheet_names
        print(f"发现工作表: {all_sheets}")

        docs: list[Document] = []
        for sheet_name in all_sheets:
            print(f"  → 正在读取工作表: {sheet_name}")
            df = pd.read_excel(file_path, sheet_name=sheet_name)  # 读取当前工作表

            for i, row in df.iterrows():
                cells = [self._cell_to_str(v) for v in row.values.tolist()]
                cells = [c for c in cells if c]
                if not cells:
                    continue
                row_text = " | ".join(cells)
                docs.append(Document(
                    page_content=row_text, 
                    metadata={
                        "row_index": int(i),
                        "sheet": sheet_name  # 新增工作表名称
                    }
                ))
        return docs


    def build_index(self, file_path: str):
        docs = self.load_excel_to_docs(file_path)
        text_splitter = RecursiveCharacterTextSplitter(chunk_size=500, chunk_overlap=50)
        split_docs = text_splitter.split_documents(docs)

        self._rows = [(d.page_content, d.metadata or {}) for d in split_docs]
        self._source_fingerprint = f"excel::{Path(file_path).resolve()}"
        print(f"✅ 文本知识库构建完成：{len(self._rows)} chunks")


    def ensure_loaded(self, file_path: str):
        fp = f"excel::{Path(file_path).resolve()}"
        if self._rows is not None and self._source_fingerprint == fp:
            return
        self.build_index(file_path)


    def search(self, query, k=3):
        """检索最相关的片段"""
        if not self._rows:
            return "知识库未初始化"

        q = (query or "").strip()
        if not q:
            return "查询不能为空"

        def tokenize(text: str) -> set[str]:
            parts = re.findall(r"[A-Za-z0-9_-]+|[\u4e00-\u9fff]+", text)
            return {p.lower() for p in parts if p}

        q_tokens = tokenize(q)

        scored: list[tuple[float, str, dict]] = []
        for text, meta in self._rows:
            d = text or ""
            d_tokens = tokenize(d)
            overlap = len(q_tokens & d_tokens)
            sim = SequenceMatcher(None, q.lower(), d.lower()).ratio()
            score = overlap * 1.0 + sim * 0.5
            if score > 0:
                scored.append((score, d, meta))

        scored.sort(key=lambda x: x[0], reverse=True)
        top = scored[: max(1, int(k))]
        if not top:
            return "未检索到相关内容"

        parts: list[str] = []
        for score, text, meta in top:
            prefix = ""
            if isinstance(meta, dict) and meta:
                prefix = f"[sheet={meta.get('sheet')}, row={meta.get('row_index')}, score={score:.3f}] "
            parts.append(prefix + text)
        return "\n\n--- 分隔线 ---\n\n".join(parts)


experience_reader = ExperienceFileReader(False)
excel = ExcelCaseReader(False)
ai_excel = AiExcelCaseReader(False)
excel_knowledge_base = ExcelKnowledgeBase()

# 2.工具
@tool
def search_excel_knowledge_base(query: str) -> str:
    """
    用于查询jenkins review工作记录表的历史数据或背景信息。
    输入是问题或关键词，返回相关的表格片段。
    """
    # 懒加载：避免 graph 启动时就全量建索引失败/过慢
    excel_knowledge_base.ensure_loaded(experience_reader.filename)
    return excel_knowledge_base.search(query)


@tool
def get_experience_file_name():
    """拿到jenkins review工作记录表的路径"""
    return experience_reader.filename

@tool
def get_excel_file_name():
    """拿到case_analyze_new的路径"""
    return excel.filename

# @tool
# def read_value(row,col):
#     """读取jenkins review工作记录表里的值"""
#     return experience_reader._read_value(row,col)

@tool
def write_value(row: int, col: int, value: str) -> str:
    """
    在 Excel 中写入指定单元格的值
    Args:
        row: 行号（从1开始，整数）
        col: 列号（从1开始，整数）
        value: 要写入的值
    """
    if row < 1 or col < 1:
        raise ValueError("行/列号不能为负")
    
    # 写入逻辑
    filename = ai_excel.filename
    ai_excel._write_value(row, col, value)
    ai_excel._save_excel(filename)


# @tool
# def send_excel_content_in_chunks(
#     file_path: str,
#     start_row: int = 0,
#     chunk_size: int = 50
# ) -> str:
#     """
#     分段读取 Excel 文件内容，避免单次发送超长导致模型报错。
#     每次读取指定行数，返回文本格式内容，可多次调用读取全部数据。
    
#     Args:
#         file_path: Excel 文件路径
#         start_row: 从第几行开始读取（默认 0，第一行）
#         chunk_size: 每次读取多少行（默认 50 行，安全不超限）
    
#     Returns:
#         分段后的 Excel 文本内容
#     """
#     # 读取 Excel
#     df = pd.read_excel(file_path)
    
#     # 截取分段数据
#     end_row = start_row + chunk_size
#     chunk_df = df.iloc[start_row:end_row]
    
#     # 转成干净文本
#     result = f"📊 Excel 分段数据（行 {start_row} ~ {end_row - 1}）\n\n"
#     result += chunk_df.to_string(index=False)
    
#     return result


# 3.多模态模型
model = init_chat_model(
    model="qwen3.5-omni-plus",
    model_provider="openai",
    base_url=os.getenv("DASHSCOPE_BASE_URL"),
    api_key=os.getenv("DASHSCOPE_API_KEY"),
    # DashScope/OpenAI-compat 偶发 5xx 时更稳
    timeout=60,
    max_retries=6,
)

# 4.Agent系统提示词
system_prompt = """
你是专业的 Excel 自动化分析师。

你拥有一个强大的知识库检索工具 `search_excel_knowledge_base`。
当用户的问题涉及历史数据、复杂的背景信息或大文件内容时：
1. 必须先调用 `search_excel_knowledge_base` 获取相关信息。
2. 基于检索到的表格信息进行分析。
3. 不要编造数据。

任务流程：
1. 读取 case_analyze_new.xlsx
2. 根据 root cause 列进行相似原因归类。
3. 调用 save_ai_analyze_result 工具自动生成表格。

输出要求：
- 思考过程用中文
- 写入 Excel 内容必须用英文

"""

# 5.创建Agent
agent = create_agent(
    model=model,  # 模型
    tools=[search_excel_knowledge_base,
           get_excel_file_name,
           get_experience_file_name,
           write_value],  # 工具
    system_prompt=system_prompt  # 系统提示词
)