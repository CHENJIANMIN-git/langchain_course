from langchain.chat_models import init_chat_model
from langchain_tavily import TavilySearch
from langchain.agents import create_agent
from langchain_core.tools import tool
from src.jenkins_auto_review import *
import os
import pandas as pd



experience_reader = ExperienceFileReader(False)
excel = ExcelCaseReader(False)
ai_excel = AiExcelCaseReader(False)

# 1.加载环境变量
from dotenv import load_dotenv
load_dotenv()

# 2.工具
@tool
def get_experience_dict():
    """返回一个字典，格式为:
    {
        "20250732": {
            'lte-stack-6: KPI-Successful-Report': {
                'fail_reason': ['reason1', 'reason2'],
                'root_case': ['cause1', 'cause2']
            }
        }
    }    
    """
    return experience_reader.get_experience_dict_from_file()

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


@tool
def send_excel_content_in_chunks(
    file_path: str,
    start_row: int = 0,
    chunk_size: int = 50
) -> str:
    """
    分段读取 Excel 文件内容，避免单次发送超长导致模型报错。
    每次读取指定行数，返回文本格式内容，可多次调用读取全部数据。
    
    Args:
        file_path: Excel 文件路径
        start_row: 从第几行开始读取（默认 0，第一行）
        chunk_size: 每次读取多少行（默认 50 行，安全不超限）
    
    Returns:
        分段后的 Excel 文本内容
    """
    # 读取 Excel
    df = pd.read_excel(file_path)
    
    # 截取分段数据
    end_row = start_row + chunk_size
    chunk_df = df.iloc[start_row:end_row]
    
    # 转成干净文本
    result = f"📊 Excel 分段数据（行 {start_row} ~ {end_row - 1}）\n\n"
    result += chunk_df.to_string(index=False)
    
    return result


# 3.多模态模型
model = init_chat_model(
    model="qwen3-omni-flash-realtime-2025-09-15",
    model_provider="openai",
    base_url=os.getenv("DASHSCOPE_BASE_URL"),
    api_key=os.getenv("DASHSCOPE_API_KEY")
)

# 4.Agent系统提示词
system_prompt = """
你是专业的Excel自动化分析师。

任务：
1. 读取 case_analyze_new.xlsx
2. 根据 root cause 列进行**相似原因归类**
   例如：
   - Known issue--3849
   - Known issue -- FGSG2-3849
   合并为：Known issue - 3849
3. 输出英文结果，包含：
   - root_cause_group（归类后的原因）
   - count（数量）
   - cases（相关case列表）
4. 调用 save_ai_analyze_result 工具自动生成表格
5. 最终表格名：ai_analyze.xlsx，与源文件同目录

输出要求：
- 思考过程用中文
- 写入Excel内容必须用英文
"""

# 5.创建Agent
agent = create_agent(
    model=model,  # 模型
    tools=[get_excel_file_name,
           get_experience_file_name,
           get_experience_dict,
           write_value,
           send_excel_content_in_chunks],  # 工具
    system_prompt=system_prompt  # 系统提示词
)