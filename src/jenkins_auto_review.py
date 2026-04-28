import logging
from pyexpat import ParserCreate
import os,re
import json
from time import sleep
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.styles import Font
from openpyxl.styles import Border, Side
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl import Workbook

from src.parameters import *
from difflib import SequenceMatcher


EXCEL_NAME = 'case_analyze_new.xlsx'
EXPERIENCE_FILE_NAME = 'jenkins review工作记录表.xlsx'
AI_FILE_NAME = 'ai_analyze.xlsx'
MARKDOWN_FILE_NAME = 'onenote.md'

BT_TITLE = 'BT'
EFEMTO3_TITLE = 'eFemto3'
MASTER_TITLE = 'Master'
EFMETO4_TITLE = 'eFemto4'
OTHER_TITLE = 'engineering build'

EFEMTO3_TESTPLAN = "Verizon-eFemto-Phase-2"
EFEMTO4_TESTPLAN = "Verizon-eFemto4"

BASE_URL = "https://axyomcore.atlassian.net/browse/"

COL_NUM = {
    "case": 1,
    "qa": 2,
    "process": 3,
    "fail_reason": 4,
    "root_cause": 5,
    "comment": 6
}

COL_ALPHABET = {
    "case": 'A',
    "qa": 'B',
    "process": 'C',
    "fail_reason": 'D',
    "root_cause": 'E',
    "comment": 'F'
}

SHEET_NUM = {
    'main': 0,
    'url': 1,
    'jira_comment': 2
}

class ExcelCaseReader:
    def __init__(self,is_remove_web):
        self.is_remove_web = is_remove_web
        self.filename = self._return_excel_filename()
        self.workbooks = openpyxl.load_workbook(self.filename)
        self.sheet = self.workbooks.worksheets[0]
        self.max_row = 0
        self.max_col = 0
        self.colors = {
            "red": "FF0000",
            "yellow": "FFFF00", 
            "green": "C5DFB4",
            "blue": "04B0F1",
            "orange": "FFA500",
            "gray": "808080",
            "ligth_blue": "DFEBF6"
        }
        self.thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        self.no_border = Border(
            left=Side(style=None),
            right=Side(style=None),
            top=Side(style=None),
            bottom=Side(style=None)
        )
        self.font = Font(name="等线", size=10)
        self.bt_cases = {}
        self.efemto3_5x_cases = {}
        self.efemto3_master_cases = {}
        self.efemto4_cases = {}
        self.other_cases = {}
        self.jira_comment = {}


    def __del__(self):
        self.workbooks.active = self.workbooks.worksheets[0]


    def _return_excel_filename(self):
        current_dir = os.path.dirname(__file__)
        filename = os.path.join(current_dir,EXCEL_NAME)
        return filename


    @property
    def file_is_exist(self):
        if not os.path.exists(self.filename):
            print(f'File is not exist: {self.filename}')
            return False
        else:
            return True


    def set_row_and_col_dimensions(self):
        for i in range(1,self.sheet.max_row):
            self.sheet.row_dimensions[i].height = 15
        self.sheet.column_dimensions[COL_ALPHABET['case']].width = 66
        self.sheet.column_dimensions[COL_ALPHABET['qa']].width = 7
        self.sheet.column_dimensions[COL_ALPHABET['process']].width = 8
        self.sheet.column_dimensions[COL_ALPHABET['fail_reason']].width = 70
        self.sheet.column_dimensions[COL_ALPHABET['root_cause']].width = 70
        self.sheet.column_dimensions[COL_ALPHABET['comment']].width = 70


    def __get_case_number(self,case_title):
        try:
            if 'lte-stack' in case_title and case_title != None:
                case_number = re.findall(r'\d+',case_title)[0]
                return case_number
            else:
                logging.warning(f"There is no lte-stack case. Please check in excel.")
                return ''
        except TypeError as e:
            logging.error(f"{e}, case_title={case_title}")

    
    def clear_all_content(self):
        try:
            for row in self.sheet.iter_rows(min_row=2):
                for cell in row:
                    cell.value = None
                    cell.border = None
                    cell.fill = PatternFill()
                    cell.font = self.font
            self._save_excel(filename=self.filename)
        except Exception as e:
            logging.error(f"Clear all content fail,{e}")
    

    def set_all_border(self, max_col=COL_NUM['comment']):
        for col in range(1,max_col+1):
            for row in range(1,self.last_row):
                cell = self.sheet.cell(row,col)
                cell.border = self.thin_border


    def open_excel(self):
        os.startfile(self.filename)


    def _save_excel(self,filename):
        self.workbooks.save(filename)


    def _write_value(self,row,col,value):
        cell = self.sheet.cell(row,col)
        cell.value = value
        cell.font = self.font


    def _read_value(self,row,col):
        cell = self.sheet.cell(row,col)
        return cell.value if cell.value else ""


    def fill_fail_cases_dict_to_excel(self,fail_case_dict,fail_reason_dict):
        try:
            self.clear_all_content()
            self.set_row_and_col_dimensions()
            self.last_row = 2
            self.__categorize_fail_cases(fail_case_dict,fail_reason_dict)
            self.__write_fail_cases(BT_TITLE,self.bt_cases)
            self.__write_fail_cases(EFEMTO3_TITLE,self.efemto3_5x_cases)
            self.__write_fail_cases(MASTER_TITLE,self.efemto3_master_cases)
            self.__write_fail_cases(EFMETO4_TITLE,self.efemto4_cases)
            self.__write_fail_cases(OTHER_TITLE,self.other_cases)
            self.set_all_border()
            if self.sheet == self.workbooks.worksheets[0]:
                self.__write_spend_time()
            self._save_excel(filename=self.filename)
        except Exception as e:
            logging.error(f"Fill fail cases to excel fail,{e}")


    def __set_cell_background(self, row, col, color):
        cell = self.sheet.cell(row=row, column=col)
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")


    def __write_fail_cases(self, title, fail_cases_dict):
        self._write_value(row=self.last_row, col=COL_NUM['case'], value=title)
        self.__set_cell_background(row=self.last_row, col=COL_NUM['case'], color=self.colors['blue'])
        self.last_row += 1
        for build_name, entry_dict in fail_cases_dict.items():
            self._write_value(row=self.last_row, col=COL_NUM['case'], value=build_name)
            self.__set_cell_background(row=self.last_row, col=COL_NUM['case'], color=self.colors['green'])
            self.last_row += 1
            for i in range(len(entry_dict['case'])):
                if self.is_remove_web and title == MASTER_TITLE and "WebApp" in entry_dict['case'][i]:
                    continue
                self._write_value(row=self.last_row, col=COL_NUM['case'], value=entry_dict['case'][i])
                if self.sheet == self.workbooks.worksheets[0]:   # 只有sheet是第一页的时候才写fail_reason
                    self._write_value(row=self.last_row, col=COL_NUM['fail_reason'], value=entry_dict['fail_reason'][i])
                self.last_row += 1


    def __categorize_fail_cases(self, fail_cases_dict, fail_reason_dict):
        for build_name, fail_case_list in fail_cases_dict.items():
            entry = {
                'case': fail_case_list,
                'fail_reason': fail_reason_dict.get(build_name, '')
            }
            if 'dual_cell' in build_name or 'bt' in build_name:
                self.bt_cases[build_name] = entry
            elif '5.' in build_name:
                self.efemto3_5x_cases[build_name] = entry
            elif 'Verizon-eFemto4' in build_name:
                self.efemto4_cases[build_name] = entry
            elif 'verizon_efemto' in build_name or 'tm500_fdd' in build_name or '6.' in build_name:
                self.efemto3_master_cases[build_name] = entry
            else:
                self.other_cases[build_name] = entry


    def _is_valid_title(self,case_title):
        return case_title and (('lte-stack' in str(case_title)) or ('4g-5g-combo' in str(case_title)))


    def _is_strings_similar(self, str1, str2, threshold=0.5):
        """检查两个字符串是否相似"""
        if not str1 or not str2:
            return False
        
        similarity = SequenceMatcher(None, str1, str2).ratio()
        return similarity >= threshold


    def __return_case_root_cause(self, target_case_title, target_fail_reason):
        write_root_cause_list = []
        
        for date, case_dict in self.experience_dict.items():
            for case_title, case_info in case_dict.items():
                if target_case_title.replace(" ","") == case_title.replace(" ",''):
                    fail_reason_list = case_info['fail_reason']
                    root_cause_list = case_info['root_cause']
                    
                    for fail_reason in fail_reason_list:
                        if self._is_strings_similar(target_fail_reason, fail_reason, 0.5):
                            write_root_cause_list.extend(root_cause_list)
        
        # 去重，避免重复的root_cause
        write_root_cause_list = [root_cause.strip() for root_cause in write_root_cause_list]
        unique_root_causes = self.__remove_root_cause_duplicates(write_root_cause_list)
        return '\r\n\n'.join(unique_root_causes)


    def __remove_root_cause_duplicates(self, write_root_cause_list):
        out = []
        for root_cause in write_root_cause_list:
            if 'Analyze:' not in root_cause:
                root_cause = f"Analyze: {root_cause.strip()}"
            else:
                tmp = [s.strip() for s in root_cause.split("Analyze:")]  # 去除'Analyze:'后面的字符串的空格
                root_cause = 'Analyze: '.join(tmp)
            if root_cause not in out:
                out.append(root_cause)
        return out


    def fill_root_cause_to_excel(self):
        experience_reader = ExperienceFileReader(True)
        self.experience_dict = experience_reader.get_experience_dict_from_file()
        for row in range(1, self.sheet.max_row):
            case_title = self._read_value(row, COL_NUM['case'])
            fail_reason = self._read_value(row, COL_NUM['fail_reason'])
            if self._is_valid_title(case_title):
                root_causes = self.__return_case_root_cause(case_title, fail_reason)
                self._write_value(row, COL_NUM['root_cause'], root_causes)
    
        self._save_excel(self.filename)


    def __write_spend_time(self):
        names = ['wj', 'zxy', 'cjm', 'wyt']
        self.last_row += 3

        self._write_value(self.last_row, 1, '花费时间统计：')
        self.__set_cell_background(self.last_row, 1, self.colors['ligth_blue'])
        self._write_value(self.last_row, 2, '/day')
        self.__set_cell_background(self.last_row, 2, self.colors['ligth_blue'])

        for name in names:
            self.last_row += 1
            self._write_value(self.last_row, 1, name)
            self.__set_cell_background(self.last_row, 1, self.colors['ligth_blue'])
            self.__set_cell_background(self.last_row, 2, self.colors['ligth_blue'])


    def _write_hyperlink(self, row, col, url, display_text=None):
        """写入超链接到指定单元格"""
        cell = self.sheet.cell(row, col)
        if display_text is None:
            display_text = url
        
        cell_ref = cell.coordinate
        hyperlink = Hyperlink(ref=cell_ref, target=url)
        cell.hyperlink = hyperlink
        cell.value = display_text
        cell.font = Font(name="等线", size=10, color="0000FF", underline="single")
        return cell


    def __read_root_cause(self):
        max_row = self.workbooks.worksheets[SHEET_NUM['main']].max_row        
        for row in range(1,max_row):
            self.sheet = self.workbooks.worksheets[SHEET_NUM['main']]
            root_cause = self._read_value(row,COL_NUM['root_cause'])

            self.__find_known_issue(row,root_cause,'FGSG2-')
            self.__find_known_issue(row,root_cause,'VLCSQA-')


    def __find_known_issue(self, row, root_cause, keyword):
        pattern = rf'({re.escape(keyword)}\d+)'
        if root_cause and keyword in root_cause:
            key = re.findall(pattern,root_cause)[0]
            key = BASE_URL + key
            self.jira_comment.setdefault(key, [])  # 如果key不存在则初始化为空列表
            self.sheet = self.workbooks.worksheets[SHEET_NUM['url']]
            case_url = self._read_value(row,1)
            self.jira_comment[key].append(case_url)


    def write_jira_comment(self, version=""):
        self.__read_root_cause()
        self.sheet = self.workbooks.worksheets[SHEET_NUM['jira_comment']]
        self.clear_all_content()
        self.last_row = 2
        for key,value_list in self.jira_comment.items():
            new_value = f'Present in {version}\r\n' + '\r\n'.join(value_list)
            self._write_hyperlink(self.last_row, 1, key)
            self._write_value(self.last_row, 2, new_value)
            self.last_row += 1
        self.set_all_border(max_col=2)
        self._save_excel(self.filename)


class ExperienceFileReader(ExcelCaseReader):
    def __init__(self, is_remove_web=None):
        super().__init__(is_remove_web)
        self.experience_dict = {}
        self.filename = self._return_excel_filename()
        self.workbooks = openpyxl.load_workbook(self.filename)
    

    def __del__(self):
        pass


    def _return_excel_filename(self):
        current_dir = os.path.dirname(__file__)
        filename = os.path.join(current_dir,EXPERIENCE_FILE_NAME)
        return filename


    def __append_unique_value(self, target_list, value):
        if value and value not in target_list:
            target_list.append(value)


    def get_experience_dict_from_file(self):
        '''
        return: 
        {
            "20250732": {
                'lte-stack-6: KPI-Successful-Report': {
                    'fail_reason': ['reason1', 'reason2'],
                    'root_case': ['cause1', 'cause2']
                }
            }
        }
        '''
        for sheet in self.workbooks.worksheets:
            self.sheet = sheet
            if not sheet.title.isdigit():
                continue
            
            for row in range(1, self.sheet.max_row):
                case_title = self._read_value(row, COL_NUM['case'])
                fail_reason = self._read_value(row, COL_NUM['fail_reason'])
                root_cause = self._read_value(row, COL_NUM['root_cause'])
                
                if self._is_valid_title(case_title):
                    case_title = case_title.replace(" ","")
                    self.experience_dict.setdefault(sheet.title, {})
                    self.experience_dict[sheet.title].setdefault(case_title, {
                        'fail_reason': [],
                        'root_cause': []
                    })
                    
                    self.__append_unique_value(
                        self.experience_dict[sheet.title][case_title]['fail_reason'], 
                        fail_reason
                    )
                    self.__append_unique_value(
                        self.experience_dict[sheet.title][case_title]['root_cause'], 
                        root_cause
                    )

        return self.experience_dict


    def __return_known_issue_comment_and_url(self, root_cause, issue_str=FGSG2):
        comment_in_testlink, issue_url = self.__extract_issue_and_comment(root_cause, issue_str)
        return comment_in_testlink, issue_url
        

    def __extract_issue_and_comment(self, root_cause: str, issue_str):
        escaped_issue_str = re.escape(issue_str)
        pattern = re.compile(rf'({escaped_issue_str}\d+)([^\r\n]*)', re.IGNORECASE)

        if not root_cause:
            return "", ""
        match = pattern.search(root_cause)
        if not match:
            return "", ""
        issue_num = match.group(1)
        # 捕获从 issue 开始到行尾的内容作为展示（含后续描述）
        comment = (match.group(1) + match.group(2)).strip()  # 如 FGSG2-1720: xxx
        issue_url = BASE_URL + issue_num
        return comment, issue_url


    def __ensure_path(self, d: dict, *keys):
        cur = d
        for k in keys:
            if k not in cur:
                cur[k] = {}
            cur = cur[k]
        return cur


    def __remove_empty_dicts(self, d: dict):
        """
        递归删除空字典
        如果某个构建下没有任何用例，删除该构建
        如果某个测试计划下没有任何构建，删除该测试计划
        如果某个项目下没有任何测试计划，删除该项目
        """
        if not isinstance(d, dict):
            return d
        
        keys_to_remove = []
        for key, value in d.items():
            if isinstance(value, dict):
                self.__remove_empty_dicts(value)
                if not value:
                    keys_to_remove.append(key)
        
        for key in keys_to_remove:
            del d[key]
        
        return d


    def _title_include_testplan(self, case_title):
        for _, testplan_list in TEST_PLANS.items():
            # 按长度倒序，优先长名称
            for testplan in sorted(testplan_list, key=len, reverse=True):
                if testplan in case_title:
                    return True, testplan
        return False, ""


    def __root_cause_include_consider_pass(self, root_cause:str):
        if root_cause:
            lower_root_cause = root_cause.lower()
            return any(keyword.lower() in lower_root_cause for keyword in CONSIDER_PASS_KEYWORD_LIST)
        return False


    def get_first_sheet_known_issue(self):
        '''
        return: (fail_cases_dict, block_cases_dict, consider_pass_cases_dict)
        
        fail_cases_dict: root cause 包含 "Known issue FGSG2-" 的用例
        block_cases_dict: root cause 包含 "Known issue VLCSQA-" 的用例
        consider_pass_cases_dict: root cause 包含 "consider pass" 的用例
        
        每个字典的结构：
        {
            "lte-stack": {
                "Verizon-eFemto-Phase-2": {
                    "5.10.2": {
                        "case_title": {
                            "comment_in_testlink": "...",
                            "issue_url": "..."
                        }
                    }
                }
            }
        }
        '''
        fail_cases_dict = {}
        block_cases_dict = {}
        consider_pass_cases_dict = {}
        current_testlink_project = ""
        current_testplan_name = ""
        current_build_name = ""

        self.sheet = self.workbooks.worksheets[0]
        for row in range(1, self.sheet.max_row+1):
            case_title = self._read_value(row, COL_NUM['case'])
            root_cause = self._read_value(row, COL_NUM['root_cause'])
            comment = self._read_value(row, COL_NUM['comment'])
            if not case_title:
                continue

            if EFEMTO3_TESTPLAN in case_title:
                current_testlink_project = "lte-stack"
                current_testplan_name = EFEMTO3_TESTPLAN
                current_build_name = case_title.split(" ")[1]
                self.__ensure_path(fail_cases_dict, current_testlink_project, current_testplan_name, current_build_name)
                self.__ensure_path(block_cases_dict, current_testlink_project, current_testplan_name, current_build_name)
                self.__ensure_path(consider_pass_cases_dict, current_testlink_project, current_testplan_name, current_build_name)

            elif EFEMTO4_TESTPLAN in case_title:
                current_testlink_project = "4G-5G Combo"
                current_testplan_name = EFEMTO4_TESTPLAN
                current_build_name = case_title.split(" ")[1]
                self.__ensure_path(fail_cases_dict, current_testlink_project, current_testplan_name, current_build_name)
                self.__ensure_path(block_cases_dict, current_testlink_project, current_testplan_name, current_build_name)
                self.__ensure_path(consider_pass_cases_dict, current_testlink_project, current_testplan_name, current_build_name)

            elif self._title_include_testplan(case_title)[0]:
                current_testlink_project = "lte-stack"
                current_testplan_name = self._title_include_testplan(case_title)[1]
                # 按照 testplan 名称分割，获取后面的 build_name
                # 找到 testplan_name 在字符串中的位置，然后提取后面的内容
                testplan_index = case_title.find(current_testplan_name)
                if testplan_index != -1:
                    # 从 testplan_name 结束位置开始，去掉空白字符
                    build_name_start = testplan_index + len(current_testplan_name)
                    current_build_name = case_title[build_name_start:].strip()
                else:
                    current_build_name = ""
                self.__ensure_path(fail_cases_dict, current_testlink_project, current_testplan_name, current_build_name)
                self.__ensure_path(block_cases_dict, current_testlink_project, current_testplan_name, current_build_name)
                self.__ensure_path(consider_pass_cases_dict, current_testlink_project, current_testplan_name, current_build_name)

            elif self._is_valid_title(case_title) and current_testlink_project:
                if self.__root_cause_include_consider_pass(root_cause):
                    case_dict = self.__ensure_path(
                        consider_pass_cases_dict,
                        current_testlink_project,
                        current_testplan_name,
                        current_build_name
                    )
                    case_dict.setdefault(case_title, {})
                    case_dict[case_title]["comment_in_testlink"] = root_cause + '\r\n' + comment
                    case_dict[case_title]["issue_url"] = ""
                
                elif root_cause and (FGSG2 in root_cause or VLCSQA in root_cause):
                    if FGSG2 in root_cause:
                        target_dict = fail_cases_dict
                        issue_str = FGSG2
                    else:
                        target_dict = block_cases_dict
                        issue_str = VLCSQA
                    
                    comment_in_testlink, issue_url = self.__return_known_issue_comment_and_url(root_cause, issue_str)
                    case_dict = self.__ensure_path(
                        target_dict,
                        current_testlink_project,
                        current_testplan_name,
                        current_build_name
                    )
                    case_dict.setdefault(case_title, {})
                    if comment_in_testlink:
                        case_dict[case_title]["comment_in_testlink"] = comment_in_testlink
                    if issue_url:
                        case_dict[case_title]["issue_url"] = issue_url

        self.__remove_empty_dicts(fail_cases_dict)
        self.__remove_empty_dicts(block_cases_dict)
        self.__remove_empty_dicts(consider_pass_cases_dict)

        return fail_cases_dict, block_cases_dict, consider_pass_cases_dict


    def __get_md_file_info_from_first_sheet(self):
        '''
        return:
        {
            "lte-stack-1241:DRX-Disabled-UDP-1Mbps-DL-4-UEs":
            {
                "Failed reason": "",
                "root cause": "",
                "comment": ""
            }
        }
        '''
        ret_dict = {}
        self.sheet = self.workbooks.worksheets[0]
        for row in range(1, self.sheet.max_row+1):
            case_title = self._read_value(row, COL_NUM['case'])

            if not case_title:
                continue
            
            if not self._is_valid_title(case_title):
                continue
            
            ret_dict[case_title] = {
                "Failed reason": self._read_value(row, COL_NUM['fail_reason']) or "",
                "root cause": self._read_value(row, COL_NUM['root_cause']) or "",
                "comment": self._read_value(row, COL_NUM['comment']) or "",
            }

        return ret_dict


    def generate_md_file(self):
        md_dict = self.__get_md_file_info_from_first_sheet()
        current_dir = os.path.dirname(__file__)
        md_filename = os.path.join(current_dir,MARKDOWN_FILE_NAME)
        with open(md_filename, "w", encoding="utf-8") as md_file:
            for case_title, info in md_dict.items():
                md_file.write(f"- {case_title.strip()}\n")
                self.__write_multiline_block(md_file, "", info.get("Failed reason", ""))
                root_cause = info.get("root cause", "") or ""
                if root_cause and "Analyze:" not in root_cause:
                    root_cause = f"Analyze: {root_cause}"
                self.__write_multiline_block(md_file, "", root_cause)
                self.__write_multiline_block(md_file, "", info.get("comment", ""), skip_if_empty=True)


    def __write_multiline_block(self, md_file, label, text, skip_if_empty=False):
        if text is None:
            return
        original_text = str(text)
        if skip_if_empty and not original_text.strip():
            return
        text = original_text.replace('\r\n', '\n')
        lines = text.split('\n')

        def _emit(content):
            md_file.write(content + "\n")

        label_key = label.strip().lower()
        for idx, line in enumerate(lines):
            stripped = line.strip()
            if idx == 0:
                effective_label = label
                if label_key and stripped.lower().startswith(label_key):
                    effective_label = ""

                if stripped:
                    _emit(f"  - {effective_label}{stripped}")
                else:
                    if effective_label:
                        _emit(f"  - {effective_label}<br>")
                    else:
                        _emit("  - <br>")
                continue

            if stripped:
                _emit(f"    {stripped}")
            else:
                _emit("    <br>")


class AiExcelCaseReader(ExcelCaseReader):
    def __init__(self, is_remove_web=None):
        # 1. 先定义文件名（必须在 super() 之前！）
        self.experience_dict = {}
        self.filename = self._return_excel_filename()

        # 2. 先创建文件（关键！必须在 super() 之前！）
        self._create_excel_if_not_exists()

        # 3. 最后再调用父类（父类会加载 self.filename）
        super().__init__(is_remove_web)

        # 4. 自己再加载一次（可选）
        self.workbooks = openpyxl.load_workbook(self.filename)

    def _return_excel_filename(self):
        current_dir = os.path.dirname(__file__)
        filename = os.path.join(current_dir, AI_FILE_NAME)
        return filename

    def _create_excel_if_not_exists(self):
        """文件不存在 → 自动创建合法 xlsx"""
        if not os.path.exists(self.filename):
            wb = Workbook()
            wb.save(self.filename)
            print(f"✅ 自动创建Excel: {self.filename}")

        try:
            wb = openpyxl.load_workbook(self.filename)
            wb.close()
        except:
            if os.path.exists(self.filename):
                os.remove(self.filename)
            wb = Workbook()
            wb.save(self.filename)
            print(f"♻️  修复损坏文件: {self.filename}")