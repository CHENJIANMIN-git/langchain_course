from langchain.chat_models import init_chat_model
from langchain_tavily import TavilySearch
from langchain.agents import create_agent
from langchain_core.tools import tool
from langchain_core.documents import Document
from langchain_text_splitters import RecursiveCharacterTextSplitter
from src.jenkins_auto_review import *
import src.jenkins_auto_review as _jenkins_mod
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
        # 轻量检索：chunks + 关键词/相似度 TopK（不依赖 faiss/chromadb）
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
        """
        轻量「相似检索」：在已建好的文本块列表 `_rows` 里找与 query 最相关的若干条。

        思路（不是向量库，不调用 embedding）：
        1）把 query 和每条文档都拆成「词元集合」（英文数字串 + 连续中文）；
        2）用「词元交集数量」衡量关键词重合；用「整串字符相似度」补充模糊匹配；
        3）若 Excel 工作表名里出现了 query 里的词（例如日期 20260313），大幅加分，优先返回该 sheet 下的行。
        """
        if not self._rows:
            return "知识库未初始化"

        q = (query or "").strip()
        if not q:
            return "查询不能为空"

        def tokenize(text: str) -> set[str]:
            # 拆成若干 token：如 lte-stack-6、KPI、3849、已知问题 等，便于算「有没有共同词」
            parts = re.findall(r"[A-Za-z0-9_-]+|[\u4e00-\u9fff]+", text)
            return {p.lower() for p in parts if p}

        # 用户问题对应的 token 集合
        q_tokens = tokenize(q)
        # 每条 (分数, 文本内容, 元数据) 元数据里通常有 sheet、row_index
        scored: list[tuple[float, str, dict]] = []

        for text, meta in self._rows:
            d = text or ""
            d_tokens = tokenize(d)

            # 关键词重合：共同 token 越多，说明越「对题」
            overlap = len(q_tokens & d_tokens)
            # 整段字符的相似比例（0~1），能兜住拼写略不同、编号格式不同等情况
            sim = SequenceMatcher(None, q.lower(), d.lower()).ratio()
            # 交集权重 1.0，相似度权重 0.5，两者相加作为基础分
            score = overlap * 1.0 + sim * 0.5

            # Jenkins 表按「日期」分 sheet 时：用户 query 里若含 20260313 等，sheet 名命中则强加分，优先出该天的记录
            sheet = meta.get("sheet", "").lower()
            if sheet and any(kw in sheet for kw in q_tokens):
                score += 5.0

            # 去掉几乎无关的片段，减少噪声（只有标点或极短重合会低于阈值）
            if score > 0.1:
                scored.append((score, d, meta))

        # 分数从高到低排序，取前 k 条
        scored.sort(key=lambda x: x[0], reverse=True)
        top = scored[: max(1, int(k))]
        if not top:
            return "未检索到相关内容"

        # 拼成一段可读文本返回给模型；前缀带上 sheet/行号/分数，方便溯源
        parts: list[str] = []
        for score, text, meta in top:
            prefix = ""
            if isinstance(meta, dict) and meta:
                prefix = f"[sheet={meta.get('sheet')}, row={meta.get('row_index')}, score={score:.3f}] "
            parts.append(prefix + text)
        return "\n\n--- 分隔线 ---\n\n".join(parts)


_JENKINS_SRC_DIR = Path(_jenkins_mod.__file__).resolve().parent


def _experience_xlsx_path() -> str:
    """仅解析路径，不打开工作簿（避免 graph import 阶段读大 Excel）。"""
    return str(_JENKINS_SRC_DIR / _jenkins_mod.EXPERIENCE_FILE_NAME)


def _case_analyze_xlsx_path() -> str:
    return str(_JENKINS_SRC_DIR / _jenkins_mod.EXCEL_NAME)


_ai_excel_reader: AiExcelCaseReader | None = None


def _get_ai_excel_reader() -> AiExcelCaseReader:
    global _ai_excel_reader
    if _ai_excel_reader is None:
        _ai_excel_reader = AiExcelCaseReader(False)
    return _ai_excel_reader


_jenkins_review_kb = ExcelKnowledgeBase()
_case_analyze_kb = ExcelKnowledgeBase()


def _df_cell_str(v) -> str:
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    s = str(v)
    if s.lower() in {"nan", "none", "nat"}:
        return ""
    return s.strip()


# 2.工具
@tool
def search_excel_knowledge_base(query: str, k: int = 5) -> str:
    """
    检索「jenkins review 工作记录表」中的历史记录（按 sheet/行拼接的文本）。
    请传入 case 名片段、fail_reason 片段、root_cause 关键词或日期 sheet 名等，可多轮换关键词检索。
    k: 返回最相关的片段条数（默认 5）。
    """
    _jenkins_review_kb.ensure_loaded(_experience_xlsx_path())
    print(f"检索「jenkins review 工作记录表」中的历史记录：{query}")
    return _jenkins_review_kb.search(query, k=k)


@tool
def read_case_analyze_chunk(
    start_row: int = 0,
    max_rows: int = 25,
    sheet: int = 0,
) -> str:
    """
    分段读取 case_analyze_new.xlsx（默认第一个工作表），避免一次加载过大。
    - start_row: 从第几行开始（0 起，含表头时 0 为表头行）
    - max_rows: 最多读取多少行
    - sheet: 工作表索引（必须传入整数，0 代表第一个表，禁止传入字符串 '0'）
    """
    path = _case_analyze_xlsx_path()
    df = pd.read_excel(path, sheet_name=sheet)
    end = start_row + max(max_rows, 1)
    chunk = df.iloc[start_row:end]
    header = f"[case_analyze_new] sheet={sheet!r} 行 {start_row} ~ {end - 1}\n\n"
    return header + chunk.to_string(index=False)


@tool
def search_case_analyze_cases(keyword: str, max_matches: int = 15, sheet: int | str = 0) -> str:
    """
    在 case_analyze_new.xlsx 指定工作表中，查找任意列包含关键字的行（不区分大小写）。
    适合按 case 标题、失败现象、日志片段等定位失败用例。
    """
    kw = (keyword or "").strip().lower()
    if not kw:
        return "keyword 不能为空"
    path = _case_analyze_xlsx_path()
    df = pd.read_excel(path, sheet_name=sheet)

    def row_hits(r) -> bool:
        for v in r:
            cell = _df_cell_str(v).lower()
            if cell and kw in cell:
                return True
        return False

    mask = df.apply(row_hits, axis=1)
    hit = df.loc[mask].head(max_matches)
    if hit.empty:
        return f"未在 case_analyze_new（sheet={sheet!r}）中找到包含「{keyword}」的行"
    return f"[case_analyze_new] 共命中至多 {max_matches} 行\n\n" + hit.to_string(index=False)


@tool
def search_case_analyze_similar(query: str, k: int = 6) -> str:
    """
    在 case_analyze_new 全表（按行切块）上做轻量相似检索，适合「描述模糊」时找相近失败行。
    """
    _case_analyze_kb.ensure_loaded(_case_analyze_xlsx_path())
    print(f"在 case_analyze_new 全表（按行切块）上做轻量相似检索，适合「描述模糊」时找相近失败行：{query}")
    return _case_analyze_kb.search(query, k=k)


@tool
def get_experience_file_name():
    """拿到jenkins review工作记录表的路径"""
    return _experience_xlsx_path()

@tool
def get_excel_file_name():
    """拿到case_analyze_new的路径"""
    return _case_analyze_xlsx_path()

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
    ai = _get_ai_excel_reader()
    filename = ai.filename
    ai._write_value(row, col, value)
    ai._save_excel(filename)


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
    model="qwen3.5-omni-flash",
    model_provider="openai",
    base_url=os.getenv("DASHSCOPE_BASE_URL"),
    api_key=os.getenv("DASHSCOPE_API_KEY"),
    # DashScope/OpenAI-compat 偶发 5xx 时更稳
    timeout=60,
    max_retries=6,
)

# 4.Agent系统提示词
system_prompt = """
你是专业的 Jenkins / 测试失败分析助手。

## 数据来源（必须基于工具结果，禁止编造）
1. **当前失败用例**：`case_analyze_new.xlsx`（列含义参考：case、qa、process、fail_reason、root_cause、comment）。
2. **历史经验**：`jenkins review工作记录表`（多日期 sheet + 经验类 sheet），通过 `search_excel_knowledge_base` 检索。

## 推荐分析流程（对用户问「为什么失败 / 可能原因」时）
1. 用 `read_case_analyze_chunk` 或 `search_case_analyze_cases` / `search_case_analyze_similar` 定位 **当前** 失败行，记下 **case 标题**、**fail_reason**（及已有 root_cause/comment 若有）。
2. 用 **fail_reason 中的关键词、case 名中的 job/用例片段、Known issue 编号** 等，多次调用 `search_excel_knowledge_base` 拉取 **历史 sheet 中相近 case / 相近失败现象 / 相近 root_cause**。
3. 综合「当前表中的失败描述」与「历史记录中的 root_cause / 结论」，用中文说明：
   - 最可能的失败原因（分点，可写「高/中/低」置信度）；
   - 与历史哪类问题最像、依据是什么；
   - 若信息不足，明确写出缺什么数据、建议再查什么关键词。
4. 若用户要求写入 `ai_analyze.xlsx` 等输出表，再使用 `write_value`；仅分析时不必写表。

## 输出要求
- 推理与结论说明用 **中文**。
- 引用工具返回中的 case/原文时请简短摘录，避免超长复述。
"""

# 5.创建Agent
agent = create_agent(
    model=model,  # 模型
    tools=[
        read_case_analyze_chunk,
        search_case_analyze_cases,
        search_case_analyze_similar,
        search_excel_knowledge_base,
        get_excel_file_name,
        get_experience_file_name,
        write_value,
    ],
    system_prompt=system_prompt,
)