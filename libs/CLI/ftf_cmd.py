"""
《朝花夕拾协议》命令行
"""

from cmd import Cmd
from glob import glob
from typing import IO, List
from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from time import sleep
from colorama import Fore, init
from collections import OrderedDict
from natsort import natsorted
from libs.Common.config import (
    ACCESS_TOKEN_WARNING_DAYS,
    access_token,
    access_token_expiry,
    access_token_open_id,
    client_id,
    ftfpath,
)
from libs.Common.exceptions import AdminMode, CommandLineExit
from libs.Common.functions import log, choice, display_width, pad

import os
import re
import hashlib
import importlib
import datetime
import difflib
import math
import getpass
import bcrypt
import requests

init()


def loadcmd():
    for i in glob("libs\\ExternalCommands\\cmd_*.py"):
        plugin_file_name = i.replace("\\", ".")[0:-3]
        log("External Commands: " + plugin_file_name, "debug")
        importlib.import_module(plugin_file_name)


class FTFCmd(Cmd):
    intro = "欢迎使用《朝花夕拾协议》命令行\n"
    prompt = "[FTF Command Line] "
    doc_header = "发现了以下命令的帮助文档，输入help <命令>来查看其帮助文档:"
    undoc_header = "未发现以下命令的帮助文档，也许这些命令有显示自己帮助文档的参数，试试输入<命令> /?来查看它们:"
    misc_header = "其它帮助命令:"
    nohelp = "没有找到%s命令的帮助文档，也许这个命令有显示自己帮助文档的参数，试试输入<命令> /?来查看它们"

    def __init__(
        self,
        completekey: str = "tab",
        stdin: IO[str] | None = None,
        stdout: IO[str] | None = None,
    ) -> None:
        super().__init__(completekey, stdin, stdout)
        self.color = Fore.LIGHTGREEN_EX
        self.POSITIVE_LEVELS = ("高", "中", "低")
        self.NEGATIVE_LEVELS = ("严重", "中", "轻微")
        self.POSITIVE_ASSESS = ("积极一", "积极二", "积极三")
        self.NEGATIVE_ASSESS = ("消极一", "消极二", "消极三")
        self.WEEKLY_JUDGMENT = (
            "糟糕的一周",
            "平平无奇的一周",
            "标准的一周",
            "杰出的一周",
            "优秀的一周",
        )
        self.MONTHLY_JUDGMENT = (
            "糟糕的一个月",
            "平平无奇的一个月",
            "标准的一个月",
            "杰出的一个月",
            "优秀的一个月",
        )
        self.YEARLY_JUDGMENT = (
            "糟糕的一年",
            "平平无奇的一年",
            "标准的一年",
            "杰出的一年",
            "优秀的一年",
        )

    @property
    def YEARS(self) -> list[str]:
        """按自然顺序返回根目录下的年份文件夹"""
        return natsorted(
            i
            for i in os.listdir(ftfpath)
            if os.path.isdir(os.path.join(ftfpath, i))
        )

    def emptyline(self):
        return

    def preloop(self) -> None:
        os.system("cls")
        loadcmd()

    def default(self, line: str) -> None:
        os.system(line)

    def onecmd(self, line: str) -> bool:
        if not line == "" and not line.isspace():
            log(self.prompt + line, "info", logfile_only=True)
        try:
            callback = super().onecmd(line)
        except Exception as e:
            if isinstance(e, AdminMode) or isinstance(e, CommandLineExit):
                raise e
            print(
                f"{self.color}{Fore.LIGHTRED_EX}{e.__class__.__name__}: {str(e)}"
            )
            log(
                f"{e.__class__.__name__}: {str(e)}", "error", logfile_only=True
            )
            print(
                f"{self.color}{Fore.LIGHTRED_EX}运行时发生错误，详细信息已被写入日志"
            )
            log(
                "运行时发生错误，详细信息已被写入日志",
                "exception",
                logfile_only=True,
            )
            return False
        return callback

    def do_exit(self, args: str):
        """
        退出《朝花夕拾协议》命令行。

        语法：exit [/?]
            无参数  退出《朝花夕拾协议》命令行。
            /?      显示此帮助文档。
        """
        if args.split(" ")[0] == "/?":
            print(self.color + self.do_exit.__doc__)
            return
        raise CommandLineExit()

    def do_reload(self, args: str):
        """
        重新读取 config.ini。

        语法：reload [/?]
            无参数  重新读取 config.ini 并更新当前会话的配置。
            /?      显示此帮助文档。
        """
        if args.split(" ")[0] == "/?":
            print(self.color + self.do_reload.__doc__)
            return
        import libs.Common.config as config_module

        try:
            importlib.reload(config_module)
        except Exception as e:
            message = f"重新读取配置文件失败: {e}"
            print(f"{self.color}{message}")
            log(message, "error", logfile_only=True)
            return
        config_values = {
            "ACCESS_TOKEN_WARNING_DAYS": (
                config_module.ACCESS_TOKEN_WARNING_DAYS
            ),
            "access_token": config_module.access_token,
            "access_token_expiry": config_module.access_token_expiry,
            "access_token_open_id": config_module.access_token_open_id,
            "client_id": config_module.client_id,
            "ftfpath": config_module.ftfpath,
        }
        globals().update(config_values)
        print(f"{self.color}配置文件已重新读取")
        log("配置文件已重新读取", "info", logfile_only=True)

    def _find(self, document: str, keywords: set[str], count: int) -> int:
        if os.path.basename(document).startswith("~$"):
            return count
        doc = Document(document)
        document_friendly_name = (
            document.split("\\")[-2]
            + "/"
            + document.split("\\")[-1].removesuffix(".docx")
        )
        line = 0
        first_month_span = None
        second_month_span = None
        half_length = len(doc.paragraphs) // 2
        for paragraph in doc.paragraphs:
            line += 1
            if paragraph.text.strip() in ("跨月", "跨年"):
                if not first_month_span:
                    first_month_span = line
                elif not second_month_span:
                    second_month_span = line
                # 超过两个跨月/跨年事件由 check 命令检查
        line = 0
        for paragraph in doc.paragraphs:
            line += 1
            for keyword in keywords:
                if keyword.startswith("/") and keyword.endswith("/search"):
                    if re.search(keyword[1:-7], paragraph.text):
                        tag = None
                        if keyword != "跨月":
                            if first_month_span:
                                if (
                                    line < first_month_span
                                    and first_month_span < half_length
                                ):
                                    tag = "上跨月"
                                    colored_tag = f"{Fore.LIGHTBLUE_EX}[{tag}]{self.color}"
                                    self.has_upper_part = True
                                elif (
                                    line > first_month_span
                                    and first_month_span > half_length
                                ):
                                    tag = "下跨月"
                                    colored_tag = f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                    self.has_lower_part = True
                            if second_month_span and line > second_month_span:
                                tag = "下跨月"
                                colored_tag = (
                                    f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                )
                                self.has_lower_part = True
                        if tag:
                            print(
                                f"{self.color}{count + 1}. {colored_tag}在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-6]}的项（从整个字符串中搜索匹配项） -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. [{tag}]在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-6]}的项（从整个字符串中搜索匹配项） -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        else:
                            print(
                                f"{self.color}{count + 1}. 在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-6]}的项（从整个字符串中搜索匹配项） -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. 在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-6]}的项（从整个字符串中搜索匹配项） -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        count += 1
                elif keyword.startswith("/") and keyword.endswith("/match"):
                    if re.match(keyword[1:-6], paragraph.text):
                        tag = None
                        if keyword != "跨月":
                            if first_month_span:
                                if (
                                    line < first_month_span
                                    and first_month_span < half_length
                                ):
                                    tag = "上跨月"
                                    colored_tag = f"{Fore.LIGHTBLUE_EX}[{tag}]{self.color}"
                                    self.has_upper_part = True
                                elif (
                                    line > first_month_span
                                    and first_month_span > half_length
                                ):
                                    tag = "下跨月"
                                    colored_tag = f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                    self.has_lower_part = True
                            if second_month_span and line > second_month_span:
                                tag = "下跨月"
                                colored_tag = (
                                    f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                )
                                self.has_lower_part = True
                        if tag:
                            print(
                                f"{self.color}{count + 1}. {colored_tag}在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-5]}的项（从字符串开头匹配） -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. [{tag}]在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-5]}的项（从字符串开头匹配） -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        else:
                            print(
                                f"{self.color}{count + 1}. 在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-5]}的项（从字符串开头匹配） -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. 在{document_friendly_name}第{line}个段落中找到符合正则表达式{keyword[0:-5]}的项（从字符串开头匹配） -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        count += 1
                elif "&" in keyword:
                    if all(i in paragraph.text for i in keyword.split("&")):
                        tag = None
                        if keyword != "跨月":
                            if first_month_span:
                                if (
                                    line < first_month_span
                                    and first_month_span < half_length
                                ):
                                    tag = "上跨月"
                                    colored_tag = f"{Fore.LIGHTBLUE_EX}[{tag}]{self.color}"
                                    self.has_upper_part = True
                                elif (
                                    line > first_month_span
                                    and first_month_span > half_length
                                ):
                                    tag = "下跨月"
                                    colored_tag = f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                    self.has_lower_part = True
                            if second_month_span and line > second_month_span:
                                tag = "下跨月"
                                colored_tag = (
                                    f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                )
                                self.has_lower_part = True
                        if tag:
                            print(
                                f"{self.color}{count + 1}. {colored_tag}在{document_friendly_name}第{line}个段落中找到同时包含关键字词“{','.join(keyword.split('&'))}”的项 -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. [{tag}]在{document_friendly_name}第{line}个段落中找到同时包含关键字词“{','.join(keyword.split('&'))}”的项 -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        else:
                            print(
                                f"{self.color}{count + 1}. 在{document_friendly_name}第{line}个段落中找到同时包含关键字词“{','.join(keyword.split('&'))}”的项 -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. 在{document_friendly_name}第{line}个段落中找到同时包含关键字词“{','.join(keyword.split('&'))}”的项 -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        count += 1
                else:
                    if keyword in paragraph.text:
                        tag = None
                        if keyword != "跨月":
                            if first_month_span:
                                if (
                                    line < first_month_span
                                    and first_month_span < half_length
                                ):
                                    tag = "上跨月"
                                    colored_tag = f"{Fore.LIGHTBLUE_EX}[{tag}]{self.color}"
                                    self.has_upper_part = True
                                elif (
                                    line > first_month_span
                                    and first_month_span > half_length
                                ):
                                    tag = "下跨月"
                                    colored_tag = f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                    self.has_lower_part = True
                            if second_month_span and line > second_month_span:
                                tag = "下跨月"
                                colored_tag = (
                                    f"{Fore.LIGHTYELLOW_EX}[{tag}]{self.color}"
                                )
                                self.has_lower_part = True
                        if tag:
                            print(
                                f"{self.color}{count + 1}. {colored_tag}在{document_friendly_name}第{line}个段落中找到关键字词: {keyword} -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. [{tag}]在{document_friendly_name}第{line}个段落中找到关键字词: {keyword} -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        else:
                            print(
                                f"{self.color}{count + 1}. 在{document_friendly_name}第{line}个段落中找到关键字词: {keyword} -> {paragraph.text}"
                            )
                            log(
                                f"{count + 1}. 在{document_friendly_name}第{line}个段落中找到关键字词: {keyword} -> {paragraph.text}",
                                "info",
                                logfile_only=True,
                            )
                        count += 1
        return count

    def _check_month_span(self):
        if self.has_upper_part or self.has_lower_part:
            print(
                self.color
                + "注意：查询涉及的文档中检测到跨月或跨年事件，请注意核实查询结果的事件所属月份"
            )
            log(
                "注意：查询涉及的文档中检测到跨月或跨年事件，请注意核实查询结果的事件所属月份",
                "info",
                logfile_only=True,
            )
            if self.has_upper_part:
                print(
                    f"{self.color}{Fore.LIGHTBLUE_EX}[上跨月]{self.color}表示该事件属于查询结果所示文档的上个月"
                )
                log(
                    "[上跨月]表示该事件属于查询结果所示文档的上个月",
                    "info",
                    logfile_only=True,
                )
            if self.has_lower_part:
                print(
                    f"{self.color}{Fore.LIGHTYELLOW_EX}[下跨月]{self.color}表示该事件属于查询结果所示文档的下个月"
                )
                log(
                    "[下跨月]表示该事件属于查询结果所示文档的下个月",
                    "info",
                    logfile_only=True,
                )

    def do_find(self, args: str):
        """
        查找文档中的关键字词。

        语法：find <keywords>/<regex> in [year <years> | month <months> | only <document> | *] [/?]
            keywords        指定查找的关键字词。
                            使用空格分隔多个关键字词，表示查找包含多个关键字词的项。
                            使用“&”符号连接多个关键字词，表示查找的项中必须同时包含这些关键字词。
            regex           正则表达式。以“/”符号开头并以“/search”或“/match”结尾的字符串将被视为正则表达式。
                            正则表达式以“/search”结尾表示从整个字符串中搜索匹配项。
                            正则表达式以“/match”结尾表示从字符串开头匹配。
            year <years>    文档所属的年份，可填多个，使用空格分隔。
                            也可使用“~”表示范围，如“2023~2026”表示2023年到2026年（包含2023年和2026年）的事件记录文档。
            month <months>  文档所属的月份，可填多个，使用空格分隔。
                            也可使用“~”表示范围，如“1~3”表示1月到3月（包含1月和3月）的事件记录文档。
            only <document> 仅在指定的文档中查找关键字词。
                            若指定的文档格式为<year>/<month>，则表示在事件记录文档中查找，
                            如“2023/1”表示2023年1月的事件记录文档。
                            若指定的文档格式为<year>/annual_summary，则表示在年度总结中查找，
                            如2023/annual_summary表示2023年的年度总结。
            *               在所有文档中查找关键字词，包括年度总结。
            /?              显示此帮助文档。
        """
        if args.split(" ")[0] == "/?" or args == "":
            print(self.color + self.do_find.__doc__)
            return
        self.has_upper_part = False
        self.has_lower_part = False
        keywords = set(args.split(" in ")[0].split(" "))
        documents = list(
            OrderedDict.fromkeys(args.split(" in ")[1].split(" ")).keys()
        )
        if documents[0] == "*":
            count = 0
            for year in self.YEARS:
                docments_path = os.path.join(ftfpath, year)
                for document in natsorted(glob(f"{docments_path}\\*.docx")):
                    count = self._find(document, keywords, count)
            self._check_month_span()
            print(f"{self.color}在所有文档中共发现{count}个关键字词\n")
            log(
                f"在所有文档中共发现{count}个关键字词",
                "info",
                logfile_only=True,
            )
            log("", "info", logfile_only=True)
        elif documents[0] == "year":
            years = documents[1:]
            deduplicated_year = set()
            for year in years:
                if "~" in year:
                    start_year, end_year = year.split("~")
                    if not start_year.isdigit() or not end_year.isdigit():
                        print(f"{self.color}无效的年份范围: {year}")
                        log(
                            f"无效的年份范围: {year}",
                            "warning",
                            logfile_only=True,
                        )
                        years.remove(year)
                        continue
                    start_year, end_year = int(start_year), int(end_year)
                    if start_year > end_year:
                        print(
                            f"{self.color}无效的年份范围: {year}（起始年份大于结束年份）"
                        )
                        log(
                            f"无效的年份范围: {year}（起始年份大于结束年份）",
                            "warning",
                            logfile_only=True,
                        )
                        years.remove(year)
                        continue
                    deduplicated_year.update(
                        str(i) for i in range(start_year, end_year + 1)
                    )
                else:
                    deduplicated_year.add(year)
            deduplicated_year = natsorted(deduplicated_year)
            count = 0
            for year in deduplicated_year:
                if year not in self.YEARS:
                    print(f"{self.color}未找到{year}年的事件记录文档")
                    log(
                        f"未找到{year}年的事件记录文档",
                        "warning",
                        logfile_only=True,
                    )
                    continue
                docments_path = os.path.join(ftfpath, year)
                for document in natsorted(glob(f"{docments_path}\\*.docx")):
                    count = self._find(document, keywords, count)
            self._check_month_span()
            print(
                f"{self.color}在{', '.join(years)}这{len(deduplicated_year)}年的事件记录文档中共发现{count}个关键字词\n"
            )
            log(
                f"在{', '.join(years)}这{len(deduplicated_year)}年的事件记录文档中共发现{count}个关键字词",
                "info",
                logfile_only=True,
            )
            log("", "info", logfile_only=True)
        elif documents[0] == "month":
            months = documents[1:]
            deduplicated_month = set()
            for month in months:
                if "~" in month:
                    start_month, end_month = month.split("~")
                    if not start_month.isdigit() or not end_month.isdigit():
                        print(f"{self.color}无效的月份范围: {month}")
                        log(
                            f"无效的月份范围: {month}",
                            "warning",
                            logfile_only=True,
                        )
                        months.remove(month)
                        continue
                    start_month, end_month = int(start_month), int(end_month)
                    if start_month > end_month:
                        print(
                            f"{self.color}无效的月份范围: {month}（起始月份大于结束月份）"
                        )
                        log(
                            f"无效的月份范围: {month}（起始月份大于结束月份）",
                            "warning",
                            logfile_only=True,
                        )
                        months.remove(month)
                        continue
                    if start_month < 1 or end_month > 12:
                        print(
                            f"{self.color}无效的月份范围: {month}（月份应在1到12之间）"
                        )
                        log(
                            f"无效的月份范围: {month}（月份应在1到12之间）",
                            "warning",
                            logfile_only=True,
                        )
                        months.remove(month)
                        continue
                    deduplicated_month.update(
                        str(i) for i in range(start_month, end_month + 1)
                    )
                else:
                    deduplicated_month.add(month)
            deduplicated_month = natsorted(deduplicated_month)
            count = 0
            for year in self.YEARS:
                for month in deduplicated_month:
                    if month not in [str(i) for i in range(1, 13)]:
                        print(f"{self.color}无效的月份: {month}月")
                        log(
                            f"无效的月份: {month}月",
                            "warning",
                            logfile_only=True,
                        )
                        continue
                    docments_path = os.path.join(
                        ftfpath, year, f"{month}月.docx"
                    )
                    if not os.path.exists(docments_path):
                        print(
                            f"{self.color}未找到{year}年{month}月的事件记录文档"
                        )
                        log(
                            f"未找到{year}年{month}月的事件记录文档",
                            "warning",
                            logfile_only=True,
                        )
                        continue
                    count = self._find(docments_path, keywords, count)
            self._check_month_span()
            print(
                f"{self.color}在{', '.join(months)}月这{len(deduplicated_month)}个月的事件记录文档中共发现{count}个关键字词\n"
            )
            log(
                f"在{', '.join(months)}月这{len(deduplicated_month)}个月的事件记录文档中共发现{count}个关键字词",
                "info",
                logfile_only=True,
            )
            log("", "info", logfile_only=True)
        elif documents[0] == "only":
            count = 0
            normal_count = 0
            annual_summary_count = 0
            document = documents[1:]
            for i in document:
                if "/" not in i or len(i.split("/")) != 2:
                    print(f"{self.color}无效的文档格式: {i}")
                    log(f"无效的文档格式: {i}", "warning", logfile_only=True)
                    document.remove(i)
                    continue
                if i.split("/")[1] == "annual_summary":
                    docments_path = os.path.join(
                        ftfpath, i.split("/")[0], "年度总结.docx"
                    )
                    annual_summary_count += 1
                else:
                    docments_path = os.path.join(
                        ftfpath, i.split("/")[0], f"{i.split('/')[1]}月.docx"
                    )
                    normal_count += 1
                if not os.path.exists(docments_path):
                    if i.split("/")[1] == "annual_summary":
                        print(
                            f"{self.color}未找到{i.split('/')[0]}年的年度总结"
                        )
                        log(
                            f"未找到{i.split('/')[0]}年的年度总结",
                            "warning",
                            logfile_only=True,
                        )
                    else:
                        print(f"{self.color}未找到{i}的事件记录文档")
                        log(
                            f"未找到{i}的事件记录文档",
                            "warning",
                            logfile_only=True,
                        )
                    continue
                count = self._find(docments_path, keywords, count)
            self._check_month_span()
            if annual_summary_count > 0 and normal_count > 0:
                print(
                    f"{self.color}在{', '.join(document)}这{normal_count}个事件记录文档以及{annual_summary_count}个年度总结中共发现{count}个关键字词\n"
                )
                log(
                    f"在{', '.join(document)}这{normal_count}个事件记录文档以及{annual_summary_count}个年度总结中共发现{count}个关键字词",
                    "info",
                    logfile_only=True,
                )
            elif annual_summary_count > 0 and normal_count == 0:
                print(
                    f"{self.color}在{', '.join(document)}这{annual_summary_count}个年度总结中共发现{count}个关键字词\n"
                )
                log(
                    f"在{', '.join(document)}这{annual_summary_count}个年度总结中共发现{count}个关键字词",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}在{', '.join(document)}这{len(document)}个事件记录文档中共发现{count}个关键字词\n"
                )
                log(
                    f"在{', '.join(document)}这{len(document)}个事件记录文档中共发现{count}个关键字词",
                    "info",
                    logfile_only=True,
                )
            log("", "info", logfile_only=True)
        else:
            print(self.color + self.do_find.__doc__)

    def complete_find(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if re.match(r"find [^.*$]+ in year \w*", line):
            return [i for i in self.YEARS if i.startswith(text)]
        if re.match(r"find [^.*$]+ in month \w*", line):
            return [
                i for i in [str(i) for i in range(1, 13)] if i.startswith(text)
            ]
        if re.match(r"find [^.*$]+ in only \w*", line):
            parts = text.split("/")
            year_part = parts[0] if len(parts) > 0 else ""
            month_part = parts[1] if len(parts) > 1 else ""
            if "/" not in text:
                return [f"{y}/" for y in self.YEARS if y.startswith(year_part)]
            options = []
            for month in range(1, 13):
                month_str = str(month)
                if month_str.startswith(month_part):
                    options.append(f"{year_part}/{month_str}")
            if "annual_summary".startswith(month_part):
                options.append(f"{year_part}/annual_summary")
            return options
        if re.match(r"find [^.*$]+ in ", line) and len(line.split(" ")) == 4:
            return [
                i for i in ["*", "year", "month", "only"] if i.startswith(text)
            ]
        if len(line.split(" ")) == 3:
            return ["in"]
        return []

    def do_open(self, args: str):
        """
        打开指定的文档。

        语法：open <document> [/?]
            document    指定的文档。
                        若文档格式为<year>/<month>，则表示打开事件记录文档，如“2023/1”表示2023年1月的事件记录文档。
                        若文档格式为<year>/annual_summary，则表示打开年度总结，如2023/annual_summary表示2023
                        年的年度总结。
            /?          显示此帮助文档。
        """
        if args.split(" ")[0] == "/?" or args == "":
            print(self.color + self.do_open.__doc__)
            return
        document = args
        if document.split("/")[1] == "annual_summary":
            docments_path = os.path.join(
                ftfpath, document.split("/")[0], "年度总结.docx"
            )
        else:
            docments_path = os.path.join(
                ftfpath,
                document.split("/")[0],
                f"{document.split("/")[1]}月.docx",
            )
        if not os.path.exists(docments_path):
            if document.split("/")[1] == "annual_summary":
                print(
                    f"{self.color}未找到{document.split('/')[0]}年的年度总结"
                )
                log(
                    f"未找到{document.split('/')[0]}年的年度总结",
                    "warning",
                    logfile_only=True,
                )
            else:
                print(f"{self.color}未找到{document}的事件记录文档")
                log(
                    f"未找到{document}的事件记录文档",
                    "warning",
                    logfile_only=True,
                )
            return
        os.system(f"start {docments_path}")
        if document.split("/")[1] == "annual_summary":
            log(
                f"打开了{document.split('/')[0]}年的年度总结",
                "info",
                logfile_only=True,
            )
        else:
            log(f"打开了{document}的事件记录文档", "info", logfile_only=True)

    def complete_open(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        parts = text.split("/")
        year_part = parts[0] if len(parts) > 0 else ""
        month_part = parts[1] if len(parts) > 1 else ""
        if "/" not in text:
            return [f"{i}/" for i in self.YEARS if i.startswith(year_part)]
        if month_part == "":
            months = [
                f"{year_part}/{i}" for i in [str(i) for i in range(1, 13)]
            ]
            annual = [f"{year_part}/annual_summary"]
            return months + annual
        else:
            if month_part.startswith("a"):
                return (
                    [f"{year_part}/annual_summary"]
                    if "annual_summary".startswith(month_part)
                    else []
                )
            else:
                return [
                    f"{year_part}/{i}"
                    for i in [str(i) for i in range(1, 13)]
                    if i.startswith(month_part)
                ]

    def do_count(self, args: str):
        """
        统计年度总结中的新事物（或重大事件）以及“时期”的数量。

        语法：count [N&M | normal_period | combined_period] in <year> [/?]
            N&M                 统计新事物（或重大事件）的数量。
            normal_period       统计常规“时期”的数量。
            combined_period     统计合称“时期”的数量。
            year                年度总结所属的年份。
            /?                  显示此帮助文档。
        """
        if args.split(" ")[0] == "/?" or args == "":
            print(self.color + self.do_count.__doc__)
            return
        if args.split(" ")[0] == "N&M":
            year = args.split(" ")[2]
            docments_path = os.path.join(ftfpath, year, "年度总结.docx")
            if not os.path.exists(docments_path):
                print(f"{self.color}未找到{year}年的年度总结")
                log(f"未找到{year}年的年度总结", "warning", logfile_only=True)
                return
            doc = Document(docments_path)
            total_count = 0
            month_count = 0
            month_info = {}
            actual_records = 0
            actual_records_month = {}
            wrong_records_count = 0
            start_count = False
            for paragraph in doc.paragraphs:
                if start_count:
                    if paragraph.text == "":
                        break
                    if not paragraph.text[
                        0
                    ].isdigit() and not paragraph.text.endswith("："):
                        total_count += 1
                        month_count += 1
                        month_info[month] = month_count
                    else:
                        month_count = 0
                        month = int(
                            re.search(r"(\d+)月", paragraph.text).group(1)
                        )
                        actual_records_month[month] = (
                            int(
                                re.search(r"共(\d+)个", paragraph.text).group(
                                    1
                                )
                            )
                            if re.search(r"共(\d+)个", paragraph.text)
                            else 0
                        )
                if (
                    not start_count
                    and "新事物（或重大事件）" in paragraph.text
                ):
                    start_count = True
                    actual_records = (
                        int(
                            re.search(
                                r"(\d+)个新事物（或重大事件）", paragraph.text
                            ).group(1)
                        )
                        if re.search(
                            r"(\d+)个新事物（或重大事件）", paragraph.text
                        )
                        else 0
                    )
            print(
                f"{self.color}在{year}年的年度总结中共发现{total_count}个新事物（或重大事件）"
            )
            log(
                f"在{year}年的年度总结中共发现{total_count}个新事物（或重大事件）",
                "info",
                logfile_only=True,
            )
            for k, v in month_info.items():
                if v == actual_records_month[k]:
                    print(f"{self.color}{str(k)}月: {v}个")
                    log(f"{str(k)}月: {v}个", "info", logfile_only=True)
                else:
                    print(
                        f"{self.color}{str(k)}月: {v}个（年度总结中记录为{actual_records_month[k]}个，请更正）"
                    )
                    log(
                        f"{str(k)}月: {v}个（年度总结中记录为{actual_records_month[k]}个，请更正）",
                        "info",
                        logfile_only=True,
                    )
                    wrong_records_count += 1
            if total_count == actual_records:
                print(
                    f"{self.color}在年度总结中共发现{total_count}个新事物（或重大事件），与实际记录一致"
                )
                log(
                    f"在年度总结中共发现{total_count}个新事物（或重大事件），与实际记录一致",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}在年度总结中共发现{total_count}个新事物（或重大事件），但年度总结中记录为{actual_records}个，请更正"
                )
                log(
                    f"在年度总结中共发现{total_count}个新事物（或重大事件），但年度总结中记录为{actual_records}个，请更正",
                    "info",
                    logfile_only=True,
                )
                wrong_records_count += 1
            print(
                f"{self.color}对{year}年新事物（或重大事件）的统计与检查已完成，共发现{wrong_records_count}项记录错误"
            )
            log(
                f"对{year}年新事物（或重大事件）的统计与检查已完成，共发现{wrong_records_count}项记录错误",
                "info",
                logfile_only=True,
            )
            print()
            log("", "info", logfile_only=True)
        elif args.split(" ")[0] == "normal_period":
            year = args.split(" ")[2]
            docments_path = os.path.join(ftfpath, year, "年度总结.docx")
            if not os.path.exists(docments_path):
                print(f"{self.color}未找到{year}年的年度总结")
                log(f"未找到{year}年的年度总结", "warning", logfile_only=True)
                return
            doc = Document(docments_path)
            total_count = 0
            total_count_strong = 0
            total_count_weak = 0
            actual_total_count_strong = 0
            actual_total_count_weak = 0
            month_count = 0
            month_info = {}
            actual_records = 0
            wrong_records_count = 0
            start_count = False
            for paragraph in doc.paragraphs:
                if start_count:
                    if paragraph.text == "":
                        break
                    if not paragraph.text[
                        0
                    ].isdigit() and not paragraph.text.endswith("："):
                        total_count += 1
                        month_count += 1
                        month_info[month] = month_count
                    else:
                        month_count = 0
                        month = int(
                            re.search(r"(\d+)月", paragraph.text).group(1)
                        )
                    if "时期（强）" in paragraph.text:
                        total_count_strong += 1
                    if "时期（弱）" in paragraph.text:
                        total_count_weak += 1
                if not start_count and (
                    "常规“时期”" in paragraph.text
                    or "被称为“时期”" in paragraph.text
                ):
                    start_count = True
                    matched_records = re.search(
                        r"(\d+)个常规“时期”", paragraph.text
                    )
                    if not matched_records:
                        matched_records = re.search(
                            r"被称为“时期”的有(\d+)个", paragraph.text
                        )
                    actual_records = (
                        int(matched_records.group(1)) if matched_records else 0
                    )
                    actual_total_count_strong = (
                        int(
                            re.search(
                                r"(\d+)个强“时期”", paragraph.text
                            ).group(1)
                        )
                        if re.search(r"(\d+)个强“时期”", paragraph.text)
                        else 0
                    )
                    actual_total_count_weak = (
                        int(
                            re.search(
                                r"(\d+)个弱“时期”", paragraph.text
                            ).group(1)
                        )
                        if re.search(r"(\d+)个弱“时期”", paragraph.text)
                        else 0
                    )
            print(
                f"{self.color}在{year}年的年度总结中共发现{total_count}个常规“时期”"
            )
            log(
                f"在{year}年的年度总结中共发现{total_count}个常规“时期”",
                "info",
                logfile_only=True,
            )
            print(
                f"{self.color}其中强“时期”有{total_count_strong}个，弱“时期”有{total_count_weak}个"
            )
            log(
                f"其中强“时期”有{total_count_strong}个，弱“时期”有{total_count_weak}个",
                "info",
                logfile_only=True,
            )
            for k, v in month_info.items():
                print(f"{self.color}{str(k)}月: {v}个")
                log(f"{str(k)}月: {v}个", "info", logfile_only=True)
            if total_count == actual_records:
                print(
                    f"{self.color}在年度总结中共发现{total_count}个常规“时期”，与实际记录一致"
                )
                log(
                    f"在年度总结中共发现{total_count}个常规“时期”，与实际记录一致",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}在年度总结中共发现{total_count}个常规“时期”，但年度总结中记录为{actual_records}个，请更正"
                )
                log(
                    f"在年度总结中共发现{total_count}个常规“时期”，但年度总结中记录为{actual_records}个，请更正",
                    "info",
                    logfile_only=True,
                )
                wrong_records_count += 1
            if total_count_strong == actual_total_count_strong:
                print(
                    f"{self.color}发现强“时期”{total_count_strong}个，与实际记录一致"
                )
                log(
                    f"发现强“时期”{total_count_strong}个，与实际记录一致",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}发现强“时期”{total_count_strong}个，但年度总结中记录为{actual_total_count_strong}个，请更正"
                )
                log(
                    f"发现强“时期”{total_count_strong}个，但年度总结中记录为{actual_total_count_strong}个，请更正",
                    "info",
                    logfile_only=True,
                )
                wrong_records_count += 1
            if total_count_weak == actual_total_count_weak:
                print(
                    f"{self.color}发现弱“时期”{total_count_weak}个，与实际记录一致"
                )
                log(
                    f"发现弱“时期”{total_count_weak}个，与实际记录一致",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}发现弱“时期”{total_count_weak}个，但年度总结中记录为{actual_total_count_weak}个，请更正"
                )
                log(
                    f"发现弱“时期”{total_count_weak}个，但年度总结中记录为{actual_total_count_weak}个，请更正",
                    "info",
                    logfile_only=True,
                )
                wrong_records_count += 1
            print(
                f"{self.color}对{year}年常规“时期”的统计与检查已完成，共发现{wrong_records_count}项记录错误"
            )
            log(
                f"对{year}年常规“时期”的统计与检查已完成，共发现{wrong_records_count}项记录错误",
                "info",
                logfile_only=True,
            )
            print()
            log("", "info", logfile_only=True)
        elif args.split(" ")[0] == "combined_period":
            year = args.split(" ")[2]
            docments_path = os.path.join(ftfpath, year, "年度总结.docx")
            if not os.path.exists(docments_path):
                print(f"{self.color}未找到{year}年的年度总结")
                log(f"未找到{year}年的年度总结", "warning", logfile_only=True)
                return
            doc = Document(docments_path)
            total_count = 0
            total_count_strong = 0
            total_count_weak = 0
            actual_total_count_strong = 0
            actual_total_count_weak = 0
            month_info = []
            actual_records = 0
            wrong_records_count = 0
            start_count = False
            for paragraph in doc.paragraphs:
                if start_count:
                    if paragraph.text == "":
                        break
                    total_count += 1
                    month_info.append(
                        re.search(r"\d+~\d+月", paragraph.text).group(0)
                    )
                    if re.search(r"强.*“时期”", paragraph.text):
                        total_count_strong += 1
                    if re.search(r"弱.*“时期”", paragraph.text):
                        total_count_weak += 1
                if not start_count and "合称“时期”" in paragraph.text:
                    start_count = True
                    actual_records = (
                        int(
                            re.search(
                                r"(\d+)个合称“时期”", paragraph.text
                            ).group(1)
                        )
                        if re.search(r"(\d+)个合称“时期”", paragraph.text)
                        else 0
                    )
                    actual_total_count_strong = (
                        int(
                            re.search(
                                r"(\d+)个强“时期”", paragraph.text
                            ).group(1)
                        )
                        if re.search(r"(\d+)个强“时期”", paragraph.text)
                        else 0
                    )
                    actual_total_count_weak = (
                        int(
                            re.search(
                                r"(\d+)个弱“时期”", paragraph.text
                            ).group(1)
                        )
                        if re.search(r"(\d+)个弱“时期”", paragraph.text)
                        else 0
                    )
            if total_count == actual_records:
                print(
                    f"{self.color}在{year}年的年度总结中共发现{total_count}个合称“时期”: {', '.join([i for i in month_info])}"
                )
                log(
                    f"在{year}年的年度总结中共发现{total_count}个合称“时期”: {', '.join([i for i in month_info])}",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}在{year}年的年度总结中共发现{total_count}个合称“时期”，但年度总结中记录为{actual_records}个，请更正"
                )
                log(
                    f"在{year}年的年度总结中共发现{total_count}个合称“时期”，但年度总结中记录为{actual_records}个，请更正",
                    "info",
                    logfile_only=True,
                )
                wrong_records_count += 1
            if total_count_strong == actual_total_count_strong:
                print(
                    f"{self.color}发现强“时期”{total_count_strong}个，与实际记录一致"
                )
                log(
                    f"发现强“时期”{total_count_strong}个，与实际记录一致",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}发现强“时期”{total_count_strong}个，但年度总结中记录为{actual_total_count_strong}个，请更正"
                )
                log(
                    f"发现强“时期”{total_count_strong}个，但年度总结中记录为{actual_total_count_strong}个，请更正",
                    "info",
                    logfile_only=True,
                )
                wrong_records_count += 1
            if total_count_weak == actual_total_count_weak:
                print(
                    f"{self.color}发现弱“时期”{total_count_weak}个，与实际记录一致"
                )
                log(
                    f"发现弱“时期”{total_count_weak}个，与实际记录一致",
                    "info",
                    logfile_only=True,
                )
            else:
                print(
                    f"{self.color}发现弱“时期”{total_count_weak}个，但年度总结中记录为{actual_total_count_weak}个，请更正"
                )
                log(
                    f"发现弱“时期”{total_count_weak}个，但年度总结中记录为{actual_total_count_weak}个，请更正",
                    "info",
                    logfile_only=True,
                )
                wrong_records_count += 1
            print(
                f"{self.color}对{year}年合称“时期”的统计与检查已完成，共发现{wrong_records_count}项记录错误"
            )
            log(
                f"对{year}年合称“时期”的统计与检查已完成，共发现{wrong_records_count}项记录错误",
                "info",
                logfile_only=True,
            )
            print()
            log("", "info", logfile_only=True)
        else:
            print(self.color + self.do_count.__doc__)

    def complete_count(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if re.match(r"count (N&M|normal_period|combined_period) in \w*", line):
            return [i for i in self.YEARS if i.startswith(text)]
        if len(line.split(" ")) > 2:
            return ["in"]
        if line.startswith("count "):
            return [
                i
                for i in ["N&M", "normal_period", "combined_period"]
                if i.startswith(text)
            ]
        return []

    @staticmethod
    def _split_top_level(text: str, separator: str) -> list[str]:
        """按顶层分隔符拆分文本，忽略括号、书名号与引号内的内容"""
        parts = []
        current = []
        depth = 0
        opening = "（(《“"
        closing = "）)》”"
        for char in text:
            if char in opening:
                depth += 1
            elif char in closing:
                depth = max(0, depth - 1)
            if char == separator and depth == 0:
                parts.append("".join(current))
                current = []
            else:
                current.append(char)
        parts.append("".join(current))
        return parts

    @classmethod
    def _parse_positioning_objects(
        cls, text: str
    ) -> tuple[list[str], list[str]]:
        """解析定位物，返回合法定位物与格式问题列表"""
        objects = []
        issues = []
        for category in cls._split_top_level(text, "，"):
            if not category:
                issues.append("存在空的定位物类别")
                continue
            matched = re.match(
                r"^(?P<items>.+)等(?P<category>[^，、]+类)$", category
            )
            if not matched:
                issues.append(f"类别“{category}”应以“等X类”结尾")
                continue
            category_name = matched.group("category")
            for part in cls._split_top_level(matched.group("items"), "、"):
                if not part:
                    issues.append(f"类别“等{category_name}”中存在多余的分隔符")
                    continue
                item_match = re.match(
                    r"^(?P<name>.+?)（(?P<strength>强|弱)）"
                    r"(?P<reuse>（复用）)?$",
                    part,
                )
                if not item_match:
                    issues.append(f"定位物“{part}”应以“（强）”或“（弱）”结尾")
                    continue
                name = item_match.group("name")
                if re.search(r"（(?:强|弱)）", name):
                    issues.append(f"定位物“{part}”之间缺少顿号")
                    continue
                if "（复用）" in name:
                    issues.append(
                        f"定位物“{part}”中的“（复用）”应紧跟在" "强度标注之后"
                    )
                    continue
                objects.append(part)
        return objects, issues

    def _check_annual_summary(self, paragraphs: List[Paragraph], year: str):
        line = 0
        normal_period_start = False
        combined_period_start = False
        period_section = ""
        positioning_objects = []
        irregularity_count = 0
        last_newthing_month = 0
        last_period_month = 0
        last_combined_end = 0

        def report(message: str) -> None:
            nonlocal irregularity_count
            print(f"{self.color}{message}")
            log(message, "info", logfile_only=True)
            irregularity_count += 1

        for paragraph in paragraphs:
            line += 1
            if paragraph.text == "":
                next_text = (
                    paragraphs[line].text if line < len(paragraphs) else ""
                )
                if not next_text.startswith(
                    ("其中，共有", "以及", "年主题曲：")
                ):
                    report(
                        f"{year}年年度总结第{line}个段落: "
                        "空行位置异常，请更正"
                    )
            if line == 1 and paragraph.text != "年度总结":
                print(
                    f"{self.color}{year}年年度总结第{line}个段落: 标题不规范（应为“年度总结”），请更正"
                )
                log(
                    f"{year}年年度总结第{line}个段落: 标题不规范（应为“年度总结”），请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            if line == 2 and paragraph.text != "朝花已经绽放，是时候将它拾起":
                print(
                    f"{self.color}{year}年年度总结第{line}个段落: 应为“朝花已经绽放，是时候将它拾起”，请更正"
                )
                log(
                    f"{year}年年度总结第{line}个段落: 应为“朝花已经绽放，是时候将它拾起”，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            if line == 3 and not re.match(
                rf"^{year}年共有\d+个新事物（或重大事件）$",
                paragraph.text,
            ):
                print(
                    f"{self.color}{year}年年度总结第{line}个段落: "
                    f"应为“{year}年共有N个新事物（或重大事件）”，请更正"
                )
                log(
                    f"{year}年年度总结第{line}个段落: 应为“{year}年共有N个新事物（或重大事件）”，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            if "," in paragraph.text:
                print(
                    f"{self.color}{year}年年度总结第{line}个段落: 不应出现半角逗号，请更正"
                )
                log(
                    f"{year}年年度总结第{line}个段落: 不应出现半角逗号，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            if ":" in paragraph.text:
                print(
                    f"{self.color}{year}年年度总结第{line}个段落: 不应出现半角冒号，请更正"
                )
                log(
                    f"{year}年年度总结第{line}个段落: 不应出现半角冒号，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            year_match = re.search(
                r"(\d+)年共有(\d+)个新事物（或重大事件）", paragraph.text
            )
            if year_match and year_match.group(1) != year:
                print(
                    f"{self.color}{year}年年度总结第{line}个段落: 年份不匹配，请更正"
                )
                log(
                    f"{year}年年度总结第{line}个段落: 年份不匹配，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            month_match = re.match(r"^(\d{1,2})月", paragraph.text)
            if paragraph.text != "" and month_match:
                month_number = int(month_match.group(1))
                if month_number < 1 or month_number > 12:
                    report(
                        f"{year}年年度总结第{line}个段落: "
                        "月份异常（月份应为1到12的数字），请更正"
                    )
                if not paragraph.text.endswith("："):
                    report(f"{year}年年度总结第{line}个段落: 缺少冒号，请更正")
                if (
                    not re.search(r"共\d+个", paragraph.text)
                    and not normal_period_start
                    and not combined_period_start
                ):
                    report(
                        f"{year}年年度总结第{line}个段落: "
                        "缺少新事物（或重大事件）的数量统计"
                        "（应包含“共X个”字样），请更正"
                    )
                if not normal_period_start and not combined_period_start:
                    if (
                        paragraph.text.endswith("：")
                        and re.search(r"共\d+个", paragraph.text)
                        and not re.fullmatch(
                            r"\d{1,2}月（共\d+个）：", paragraph.text
                        )
                    ):
                        report(
                            f"{year}年年度总结第{line}个段落: "
                            "月份标题格式不规范"
                            "（应为“M月（共N个）：”），请更正"
                        )
                    if month_number != last_newthing_month + 1:
                        report(
                            f"{year}年年度总结第{line}个段落: "
                            "月份顺序异常"
                            "（应从1月起逐月递增，不重复、不缺失），"
                            "请更正"
                        )
                    last_newthing_month = month_number
            if paragraph.text.startswith("其中，共有"):
                normal_period_start = True
                if paragraphs[line - 2].text != "":
                    report(f"{year}年年度总结第{line}个段落: 未空行，请更正")
                if not re.search(r"(\d+)个常规“时期”", paragraph.text):
                    report(
                        f"{year}年年度总结第{line}个段落: "
                        "未统计常规“时期”数量，请更正"
                    )
                elif not re.fullmatch(
                    r"其中，共有\d+个常规“时期”（\d+个强“时期”"
                    r"(?:，\d+个弱“时期”)?）：",
                    paragraph.text,
                ):
                    report(
                        f"{year}年年度总结第{line}个段落: "
                        "常规“时期”统计标题格式不规范，请更正"
                    )
            if (
                re.match(r"^\d{1,2}月", paragraph.text)
                and "称为" not in paragraph.text
                and normal_period_start
            ):
                report(f"{year}年年度总结第{line}个段落: 缺少月份命名，请更正")
            if paragraph.text.startswith("以及"):
                combined_period_start = True
                if paragraphs[line - 2].text != "":
                    report(f"{year}年年度总结第{line}个段落: 未空行，请更正")
                if not re.search(r"(\d+)个合称“时期”", paragraph.text):
                    report(
                        f"{year}年年度总结第{line}个段落: "
                        "未统计合称“时期”数量，请更正"
                    )
                elif not re.fullmatch(
                    r"以及\d+个合称“时期”（\d+个强“时期”"
                    r"(?:，\d+个弱“时期”)?）：",
                    paragraph.text,
                ):
                    report(
                        f"{year}年年度总结第{line}个段落: "
                        "合称“时期”统计标题格式不规范，请更正"
                    )
            if (
                paragraph.text.startswith("年主题曲")
                and paragraphs[line - 2].text != ""
            ):
                print(
                    f"{self.color}{year}年年度总结第{line}个段落: 未空行，请更正"
                )
                log(
                    f"{year}年年度总结第{line}个段落: 未空行，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            text = paragraph.text
            if text.startswith("其中，共有"):
                period_section = "normal"
            elif text.startswith("以及"):
                period_section = "combined"
            elif text.startswith(("年主题曲：", "年文章：", "年度评估：")):
                period_section = ""
            elif period_section and text != "":
                if period_section == "normal":
                    period_month = re.fullmatch(
                        r"(\d{1,2})月（根据影响力评估，"
                        r"决定将\1月称为“(.+?)时期”）：",
                        text,
                    )
                    if period_month:
                        period_month_number = int(period_month.group(1))
                        if period_month_number <= last_period_month:
                            report(
                                f"{year}年年度总结第{line}个段落: "
                                "时期月份顺序异常"
                                "（应递增且不重复），请更正"
                            )
                        last_period_month = period_month_number
                    elif re.match(r"^\d{1,2}月", text):
                        if "称为" in text:
                            report(
                                f"{year}年年度总结第{line}个段落: "
                                "时期月份标题格式不规范"
                                "（应为“M月（根据影响力评估，决定将M月"
                                "称为“X时期”）：”），请更正"
                            )
                    else:
                        regular_period = re.fullmatch(
                            r"(.+?时期)（(强|弱)），定位物：(.+)", text
                        )
                        if not regular_period:
                            report(
                                f"{year}年年度总结第{line}个段落: "
                                "常规“时期”格式不规范"
                                "（应为“X时期（强/弱），定位物：...”），"
                                "请更正"
                            )
                        else:
                            if re.match(r"^\d+\s*[.、．]", text):
                                report(
                                    f"{year}年年度总结第{line}个段落: "
                                    "不应手动输入编号，请更正"
                                )
                            if (
                                paragraph._p.pPr is None
                                or paragraph._p.pPr.numPr is None
                            ):
                                report(
                                    f"{year}年年度总结第{line}个段落: "
                                    "缺少自动编号，请更正"
                                )
                            objects, issues = self._parse_positioning_objects(
                                regular_period.group(3)
                            )
                            positioning_objects.extend(objects)
                            for issue in issues:
                                report(
                                    f"{year}年年度总结第{line}个段落: "
                                    f"定位物格式不规范（{issue}），请更正"
                                )
                else:
                    combined_period = re.fullmatch(
                        r"(\d{1,2})~(\d{1,2})月："
                        r"(.+?时期)（(强|弱)(完全|半|非)复合“时期”），"
                        r"定位物：(.+)",
                        text,
                    )
                    if not combined_period:
                        report(
                            f"{year}年年度总结第{line}个段落: "
                            "合称“时期”格式不规范"
                            "（应为“M~N月：X时期（强/弱＋完全/半/非"
                            "复合“时期”），定位物：...”），请更正"
                        )
                    else:
                        start_month = int(combined_period.group(1))
                        end_month = int(combined_period.group(2))
                        if not 1 <= start_month <= end_month <= 12:
                            report(
                                f"{year}年年度总结第{line}个段落: "
                                "合称“时期”月份范围异常"
                                "（应为1~12且起始月不大于结束月），"
                                "请更正"
                            )
                        else:
                            if start_month <= last_combined_end:
                                report(
                                    f"{year}年年度总结第{line}个段落: "
                                    "合称“时期”月份顺序异常"
                                    "（应递增且不重叠），请更正"
                                )
                            last_combined_end = end_month
                        if re.match(r"^\d+\s*[.、．]", text):
                            report(
                                f"{year}年年度总结第{line}个段落: "
                                "不应手动输入编号，请更正"
                            )
                        if (
                            paragraph._p.pPr is None
                            or paragraph._p.pPr.numPr is None
                        ):
                            report(
                                f"{year}年年度总结第{line}个段落: "
                                "缺少自动编号，请更正"
                            )
                        objects, issues = self._parse_positioning_objects(
                            combined_period.group(6)
                        )
                        positioning_objects.extend(objects)
                        for issue in issues:
                            report(
                                f"{year}年年度总结第{line}个段落: "
                                f"定位物格式不规范（{issue}），请更正"
                            )
        if not normal_period_start:
            report(f"{year}年年度总结: 缺少常规“时期”部分，请更正")
        if not combined_period_start:
            report(f"{year}年年度总结: 缺少合称“时期”部分，请更正")
        if last_newthing_month < 12:
            report(
                f"{year}年年度总结: 月份标题应从1月连续排列至12月，" "请更正"
            )
        if "年主题曲：" not in str([p.text for p in paragraphs]):
            print(
                f"{self.color}{year}年年度总结: 缺少年主题曲部分（若没有也请标记为“无”），请更正"
            )
            log(
                f"{year}年年度总结: 缺少年主题曲部分（若没有也请标记为“无”），请更正",
                "info",
                logfile_only=True,
            )
            irregularity_count += 1
        theme_song_line = next(
            (
                paragraph.text
                for paragraph in paragraphs
                if paragraph.text.startswith("年主题曲：")
            ),
            "",
        )
        if theme_song_line:
            theme_song_names = re.findall(r"《([^》]+)》", theme_song_line)
            directory = os.path.join(ftfpath, year)
            for name in theme_song_names:
                filename = f"{year}年主题曲《{name}》.docx"
                if not os.path.exists(os.path.join(directory, filename)):
                    print(
                        f"{self.color}{year}年年度总结: 未找到主题曲文件“{filename}”，请更正"
                    )
                    log(
                        f"{year}年年度总结: 未找到主题曲文件“{filename}”，请更正",
                        "info",
                        logfile_only=True,
                    )
                    irregularity_count += 1
            for filename in os.listdir(directory):
                prefix = f"{year}年主题曲《"
                if not (
                    filename.startswith(prefix)
                    and filename.endswith("》.docx")
                ):
                    continue
                name = filename[len(prefix) : -len("》.docx")]
                if name not in theme_song_names:
                    print(
                        f"{self.color}{year}年年度总结: "
                        f"主题曲文件“{filename}”未在年度总结中列出，请更正"
                    )
                    log(
                        f"{year}年年度总结: 主题曲文件“{filename}”未在年度总结中列出，请更正",
                        "info",
                        logfile_only=True,
                    )
                    irregularity_count += 1
        if "年文章：" not in str([p.text for p in paragraphs]):
            print(
                f"{self.color}{year}年年度总结: 缺少年文章部分（若没有也请标记为“无”），请更正"
            )
            log(
                f"{year}年年度总结: 缺少年文章部分（若没有也请标记为“无”），请更正",
                "info",
                logfile_only=True,
            )
            irregularity_count += 1
        seen = set()
        for i in positioning_objects:
            if i.split("（")[0] in seen and "（复用）" not in i:
                print(
                    f"{self.color}{year}年年度总结: 存在未标明复用的定位物“{i}”，请更正"
                )
                log(
                    f"{year}年年度总结: 存在未标明复用的定位物“{i}”，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            else:
                seen.add(i.split("（")[0])
        for obj in positioning_objects:
            isreuse = False
            for y in self.YEARS:
                if y >= year:
                    continue
                annual_summary_path = os.path.join(ftfpath, y, "年度总结.docx")
                if not os.path.exists(annual_summary_path):
                    continue
                annual_summary_doc = Document(annual_summary_path)
                if (
                    obj.split("（")[0]
                    in str([p.text for p in annual_summary_doc.paragraphs])
                    and "（复用）" not in obj
                ):
                    print(
                        f"{self.color}{year}年年度总结: 存在未标明复用的定位物“{obj}”，其在{y}年年度总结中曾被使用，请更正"
                    )
                    log(
                        f"{year}年年度总结: 存在未标明复用的定位物“{obj}”，其在{y}年年度总结中曾被使用，请更正",
                        "info",
                        logfile_only=True,
                    )
                    isreuse = True
                    irregularity_count += 1
            if not isreuse and "（复用）" in obj:
                print(
                    f"{self.color}{year}年年度总结: 存在未被复用的定位物“{obj}”被标明为复用，请更正"
                )
                log(
                    f"{year}年年度总结: 存在未被复用的定位物“{obj}”被标明为复用，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
        possible_yearly_assessment = [p.text for p in paragraphs][-1]
        if possible_yearly_assessment.startswith("年度评估："):
            yearly_assessment = possible_yearly_assessment.split("：")[1]
            if yearly_assessment not in self.YEARLY_JUDGMENT:
                print(
                    f"{self.color}{year}年年度总结: 年度评估内容无效，请更正"
                )
                log(
                    f"{year}年年度总结: 年度评估内容无效，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
        else:
            print(f"{self.color}{year}年年度总结: 缺少年度评估，请更正")
            log(
                f"{year}年年度总结: 缺少年度评估，请更正",
                "info",
                logfile_only=True,
            )
            irregularity_count += 1
        return irregularity_count

    def _check_cross_span(
        self, paragraphs: List[Paragraph], year: str, month: str
    ) -> int:
        """检查事件记录中的跨月/跨年事件标记"""
        half = len(paragraphs) // 2
        spans = [
            (index, paragraph.text.strip(), index <= half)
            for index, paragraph in enumerate(paragraphs, 1)
            if paragraph.text.strip() in ("跨月", "跨年")
        ]
        irregularity_count = 0
        if len(spans) > 2:
            message = (
                f"{year}年{month}月事件记录文档: "
                f"发现超过两个跨月或跨年事件（共{len(spans)}个），请更正"
            )
            print(f"{self.color}{message}")
            log(message, "info", logfile_only=True)
            irregularity_count += 1
        for index, text, first_half in spans:
            if text != "跨年":
                continue
            if month not in ("1", "12"):
                message = (
                    f"{year}年{month}月事件记录文档第{index}个段落: "
                    "跨年事件只能出现在1月或12月的事件记录文档中，请更正"
                )
            elif month == "1" and not first_half:
                message = (
                    f"{year}年{month}月事件记录文档第{index}个段落: "
                    "1月的跨年事件应记录在文档前半部分，请更正"
                )
            elif month == "12" and first_half:
                message = (
                    f"{year}年{month}月事件记录文档第{index}个段落: "
                    "12月的跨年事件应记录在文档后半部分，请更正"
                )
            else:
                continue
            print(f"{self.color}{message}")
            log(message, "info", logfile_only=True)
            irregularity_count += 1
        return irregularity_count

    def _month_cross_spans(self, year: str, month: str) -> dict | None:
        """读取某月事件记录文档中跨月/跨年事件的分布"""
        path = os.path.join(ftfpath, year, f"{month}月.docx")
        if not os.path.exists(path):
            return None
        try:
            paragraphs = [p.text.strip() for p in Document(path).paragraphs]
        except Exception:
            return None
        half = len(paragraphs) // 2
        marks = [
            (index, text, index <= half)
            for index, text in enumerate(paragraphs, 1)
            if text in ("跨月", "跨年")
        ]
        return {
            "first": any(first for _, _, first in marks),
            "second": any(not first for _, _, first in marks),
        }

    def _check_cross_span_continuity(self, year: str) -> int:
        """检查各月事件记录文档之间的跨月/跨年事件是否连续"""
        spans = {
            month: self._month_cross_spans(year, str(month))
            for month in range(1, 13)
        }

        def get_spans(target_year: str, month: int) -> dict | None:
            if target_year == year:
                return spans[month]
            return self._month_cross_spans(target_year, str(month))

        boundaries = [(str(int(year) - 1), 12, year, 1)]
        boundaries += [
            (year, month, year, month + 1) for month in range(1, 12)
        ]
        boundaries.append((year, 12, str(int(year) + 1), 1))

        states = {}
        for left_year, left_month, right_year, right_month in boundaries:
            key = (left_year, left_month, right_year, right_month)
            left = get_spans(left_year, left_month)
            right = get_spans(right_year, right_month)
            if left is None and right is None:
                states[key] = "unknown"
            elif left is None:
                states[key] = "covered" if right["first"] else "unknown"
            elif right is None:
                states[key] = "covered" if left["second"] else "unknown"
            elif left["second"] and right["first"]:
                states[key] = "duplicate"
            elif left["second"] or right["first"]:
                states[key] = "covered"
            else:
                states[key] = "missing"

        start_keys = {}
        end_keys = {}
        for month in range(1, 13):
            prev_year = str(int(year) - 1) if month == 1 else year
            prev_month = 12 if month == 1 else month - 1
            next_year = str(int(year) + 1) if month == 12 else year
            next_month = 1 if month == 12 else month + 1
            start_keys[month] = (prev_year, prev_month, year, month)
            end_keys[month] = (year, month, next_year, next_month)

        irregularity_count = 0
        reported = set()
        for month in range(1, 13):
            if spans[month] is None:
                continue
            start_key = start_keys[month]
            end_key = end_keys[month]
            if states[start_key] == "missing" and states[end_key] == "missing":
                message = (
                    f"{year}年{month}月事件记录文档: "
                    "未发现跨月或跨年事件，请更正"
                )
                print(f"{self.color}{message}")
                log(message, "info", logfile_only=True)
                irregularity_count += 1
                reported.add(start_key)
                reported.add(end_key)

        for left_year, left_month, right_year, right_month in boundaries:
            key = (left_year, left_month, right_year, right_month)
            if key in reported:
                continue
            state = states[key]
            if state == "missing":
                message = (
                    f"{left_year}年{left_month}月与"
                    f"{right_year}年{right_month}月之间"
                    "缺少跨月或跨年事件，请更正"
                )
            elif state == "duplicate":
                message = (
                    f"{left_year}年{left_month}月与"
                    f"{right_year}年{right_month}月之间"
                    "重复出现跨月或跨年事件，请更正"
                )
            else:
                continue
            print(f"{self.color}{message}")
            log(message, "info", logfile_only=True)
            irregularity_count += 1
        return irregularity_count

    @staticmethod
    def _chinese_number(text: str) -> int | None:
        """把“二十二”这样的中文数字转换为整数"""
        digits = {
            "零": 0,
            "一": 1,
            "二": 2,
            "三": 3,
            "四": 4,
            "五": 5,
            "六": 6,
            "七": 7,
            "八": 8,
            "九": 9,
        }
        if not text or any(
            char not in digits and char != "十" for char in text
        ):
            return None
        if "十" in text:
            tens_text, _, ones_text = text.partition("十")
            tens = digits[tens_text] if tens_text else 1
            ones = digits[ones_text] if ones_text else 0
            return tens * 10 + ones
        return digits[text]

    @staticmethod
    def _chinese_number_text(number: int) -> str:
        """把整数转换为“二十二”这样的中文数字"""
        digits = "零一二三四五六七八九"
        if number < 10:
            return digits[number]
        if number < 20:
            return "十" + (digits[number % 10] if number % 10 else "")
        tens, ones = divmod(number, 10)
        return digits[tens] + "十" + (digits[ones] if ones else "")

    @staticmethod
    def _week_number(head: str) -> tuple[str, int, str] | None:
        """从周块首行提取周度编号，返回前缀、数字与原始片段"""
        matched = re.search(r"周度：([^）]*)", head)
        if matched is None:
            return None
        for segment in re.split(r"[，、]", matched.group(1)):
            found = re.match(
                r"([\u4e00-\u9fa5]+?)第([一二三四五六七八九十]+)周",
                segment,
            )
            if found is None:
                continue
            number = FTFCmd._chinese_number(found.group(2))
            if number is not None:
                return found.group(1), number, found.group(0)
        return None

    def _month_week_sequence(self, year: str, month: str) -> list[dict] | None:
        """读取某月事件记录文档中按顺序排列的周块"""
        path = os.path.join(ftfpath, year, f"{month}月.docx")
        if not os.path.exists(path):
            return None
        try:
            paragraphs = [p.text.strip() for p in Document(path).paragraphs]
        except Exception:
            return None
        parts = []
        current = []
        for text in paragraphs:
            if text == "":
                if current:
                    parts.append(current)
                current = []
                continue
            current.append(text)
        if current:
            parts.append(current)
        sequence = []
        for index, part in enumerate(parts, 1):
            if not part or part[0].startswith("月度评估："):
                continue
            label = re.search(r"周度：([^）]*)", part[0])
            week_number = self._week_number(part[0])
            sequence.append(
                {
                    "year": year,
                    "month": month,
                    "index": index,
                    "label": label.group(1) if label else "",
                    "prefix": week_number[0] if week_number else None,
                    "number": week_number[1] if week_number else None,
                    "segment": week_number[2] if week_number else "",
                }
            )
        return sequence

    def _check_week_number_continuity(self, year: str) -> int:
        """检查相邻周块的周度编号是否连续"""
        entries = []
        months = [(str(int(year) - 1), "12")]
        months += [(year, str(month)) for month in range(1, 13)]
        for target_year, month in months:
            sequence = self._month_week_sequence(target_year, month)
            if sequence:
                entries.extend(sequence)
        irregularity_count = 0
        for previous, current in zip(entries, entries[1:]):
            if current["year"] != year:
                continue
            if previous["prefix"] is None or current["prefix"] is None:
                continue
            if previous["prefix"] != current["prefix"]:
                continue
            expected = previous["number"] + 1
            if current["number"] == expected:
                continue
            message = (
                f"{current['year']}年{current['month']}月事件记录文档"
                f"第{current['index']}周（{current['label']}）: "
                f"周度编号不连续（上一周为{previous['segment']}，"
                f"应为{current['prefix']}第"
                f"{self._chinese_number_text(expected)}周），请更正"
            )
            print(f"{self.color}{message}")
            log(message, "info", logfile_only=True)
            irregularity_count += 1
        return irregularity_count

    def _check_event_record(
        self, paragraphs: List[Paragraph], year: str, month: str
    ):
        irregularity_count = self._check_cross_span(paragraphs, year, month)
        parts = []
        possible_monthly_assessment = []
        for paragraph in paragraphs:
            if paragraph.text == "":
                parts.append(possible_monthly_assessment)
                possible_monthly_assessment = []
                continue
            possible_monthly_assessment.append(paragraph.text)
        last_date = None
        for index, part in enumerate(parts, 1):
            if not part:
                continue
            week_label = f"第{index}周"
            matched_week = re.search(r"（周度：([^）]+)）", part[0])
            if matched_week:
                week_label += f"（{matched_week.group(1)}）"
            date_match = re.match(
                r"^(\d{4})年(\d{1,2})月(\d{1,2})日星期([一二三四五六日])",
                part[0],
            )
            if date_match is None:
                if re.search(r"(\d+)年(\d+)月", part[0]):
                    message = (
                        f"{year}年{month}月事件记录文档{week_label}: "
                        "首行日期格式不规范（应为“YYYY年M月D日星期X”），请更正"
                    )
                else:
                    message = (
                        f"{year}年{month}月事件记录文档{week_label}: "
                        "未记录时间，请更正"
                    )
                print(f"{self.color}{message}")
                log(message, "info", logfile_only=True)
                irregularity_count += 1
            else:
                date_year, date_month, date_day, date_weekday = (
                    date_match.groups()
                )
                if int(date_month) != int(month):
                    message = (
                        f"{year}年{month}月事件记录文档{week_label}: "
                        f"记录的月份为{date_month}月，与文档月份不符，请更正"
                    )
                    print(f"{self.color}{message}")
                    log(message, "info", logfile_only=True)
                    irregularity_count += 1
                try:
                    date = datetime.datetime(
                        int(date_year), int(date_month), int(date_day)
                    )
                except ValueError:
                    message = (
                        f"{year}年{month}月事件记录文档{week_label}: "
                        f"日期“{date_match.group(0)}”无效，请更正"
                    )
                    print(f"{self.color}{message}")
                    log(message, "info", logfile_only=True)
                    irregularity_count += 1
                else:
                    actual_weekday = "一二三四五六日"[date.weekday()]
                    if actual_weekday != date_weekday:
                        message = (
                            f"{year}年{month}月事件记录文档{week_label}: "
                            f"星期与日期不符（应为星期{actual_weekday}），请更正"
                        )
                        print(f"{self.color}{message}")
                        log(message, "info", logfile_only=True)
                        irregularity_count += 1
                    if last_date is not None and date <= last_date:
                        message = (
                            f"{year}年{month}月事件记录文档{week_label}: "
                            "日期未按顺序递增，请更正"
                        )
                        print(f"{self.color}{message}")
                        log(message, "info", logfile_only=True)
                        irregularity_count += 1
                    last_date = date
            positive_indexes = [
                i
                for i, line in enumerate(part)
                if line.startswith("正面情感评估：")
            ]
            negative_indexes = [
                i
                for i, line in enumerate(part)
                if line.startswith("负面情感评估：")
            ]
            weekly_indexes = [
                i
                for i, line in enumerate(part)
                if line.startswith("周度评估：")
            ]
            for label, indexes in (
                ("正面情感评估", positive_indexes),
                ("负面情感评估", negative_indexes),
                ("周度评估", weekly_indexes),
            ):
                if len(indexes) > 1:
                    message = (
                        f"{year}年{month}月事件记录文档{week_label}: "
                        f"{label}出现{len(indexes)}次，请更正"
                    )
                    print(f"{self.color}{message}")
                    log(message, "info", logfile_only=True)
                    irregularity_count += 1
            if (
                positive_indexes
                and negative_indexes
                and min(positive_indexes) > min(negative_indexes)
            ):
                message = (
                    f"{year}年{month}月事件记录文档{week_label}: "
                    "正面情感评估应位于负面情感评估之前，请更正"
                )
                print(f"{self.color}{message}")
                log(message, "info", logfile_only=True)
                irregularity_count += 1
            if (
                negative_indexes
                and weekly_indexes
                and min(negative_indexes) > min(weekly_indexes)
            ):
                message = (
                    f"{year}年{month}月事件记录文档{week_label}: "
                    "负面情感评估应位于周度评估之前，请更正"
                )
                print(f"{self.color}{message}")
                log(message, "info", logfile_only=True)
                irregularity_count += 1
            if weekly_indexes and max(weekly_indexes) != len(part) - 1:
                message = (
                    f"{year}年{month}月事件记录文档{week_label}: "
                    "周度评估应位于该周最后一行，请更正"
                )
                print(f"{self.color}{message}")
                log(message, "info", logfile_only=True)
                irregularity_count += 1
            if "周度：" in part[0]:
                if not weekly_indexes:
                    message = (
                        f"{year}年{month}月事件记录文档{week_label}: "
                        "缺少周度评估，请更正"
                    )
                    print(f"{self.color}{message}")
                    log(message, "info", logfile_only=True)
                    irregularity_count += 1
                else:
                    weekly_assessment = part[weekly_indexes[0]].split("：", 1)[
                        1
                    ]
                    if weekly_assessment not in self.WEEKLY_JUDGMENT:
                        message = (
                            f"{year}年{month}月事件记录文档{week_label}: "
                            "周度评估内容无效，请更正"
                        )
                        print(f"{self.color}{message}")
                        log(message, "info", logfile_only=True)
                        irregularity_count += 1
            if "正面情感评估：" not in str(part):
                print(
                    f"{self.color}{year}年{month}月事件记录文档{week_label}: 缺少正面情感评估，请更正"
                )
                log(
                    f"{year}年{month}月事件记录文档{week_label}: 缺少正面情感评估，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            else:
                positive_assessment_highest = -1
                for line in part:
                    if line.startswith("正面情感评估："):
                        if "，" in line:
                            positive_level = line.split("：")[1].split("，")[0]
                            positive_assessment = line.split("：")[1].split(
                                "，"
                            )[1]
                        else:
                            positive_level = line.split("：")[1]
                            positive_assessment = None
                        if positive_level not in self.POSITIVE_LEVELS:
                            print(
                                f"{self.color}{year}年{month}月事件记录文档{week_label}: 正面情感类型等级无效，请更正"
                            )
                            log(
                                f"{year}年{month}月事件记录文档{week_label}: 正面情感类型等级无效，请更正",
                                "info",
                                logfile_only=True,
                            )
                            irregularity_count += 1
                        if (
                            positive_assessment
                            and positive_assessment not in self.POSITIVE_ASSESS
                        ):
                            print(
                                f"{self.color}{year}年{month}月事件记录文档{week_label}: 积极情感评估等级无效，请更正"
                            )
                            log(
                                f"{year}年{month}月事件记录文档{week_label}: 积极情感评估等级无效，请更正",
                                "info",
                                logfile_only=True,
                            )
                            irregularity_count += 1
                    matched_positive_assessment = next(
                        (
                            i
                            for i in self.POSITIVE_ASSESS
                            if i in line
                            and not line.startswith("正面情感评估：")
                            and not line.startswith("负面情感评估：")
                        ),
                        None,
                    )
                    if matched_positive_assessment:
                        positive_assessment_highest = max(
                            positive_assessment_highest,
                            self.POSITIVE_ASSESS.index(
                                matched_positive_assessment
                            ),
                        )
                if (
                    positive_assessment_highest >= 0
                    and self.POSITIVE_ASSESS[positive_assessment_highest]
                    != positive_assessment
                ):
                    print(
                        f"{self.color}{year}年{month}月事件记录文档{week_label}: 积极情感评估等级错误，本周出现的最高等级为{self.POSITIVE_ASSESS[positive_assessment_highest]}，请更正"
                    )
                    log(
                        f"{year}年{month}月事件记录文档{week_label}: 积极情感评估等级错误，本周出现的最高等级为{self.POSITIVE_ASSESS[positive_assessment_highest]}，请更正",
                        "info",
                        logfile_only=True,
                    )
                    irregularity_count += 1
            if "负面情感评估：" not in str(part):
                print(
                    f"{self.color}{year}年{month}月事件记录文档{week_label}: 缺少负面情感评估，请更正"
                )
                log(
                    f"{year}年{month}月事件记录文档{week_label}: 缺少负面情感评估，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
            else:
                negative_assessment_highest = -1
                for line in part:
                    if line.startswith("负面情感评估："):
                        if "，" in line:
                            negative_level = line.split("：")[1].split("，")[0]
                            negative_assessment = line.split("：")[1].split(
                                "，"
                            )[1]
                        else:
                            negative_level = line.split("：")[1]
                            negative_assessment = None
                        if negative_level not in self.NEGATIVE_LEVELS:
                            print(
                                f"{self.color}{year}年{month}月事件记录文档{week_label}: 负面情感类型等级无效，请更正"
                            )
                            log(
                                f"{year}年{month}月事件记录文档{week_label}: 负面情感类型等级无效，请更正",
                                "info",
                                logfile_only=True,
                            )
                            irregularity_count += 1
                        if (
                            negative_assessment
                            and negative_assessment not in self.NEGATIVE_ASSESS
                        ):
                            print(
                                f"{self.color}{year}年{month}月事件记录文档{week_label}: 消极情感评估等级无效，请更正"
                            )
                            log(
                                f"{year}年{month}月事件记录文档{week_label}: 消极情感评估等级无效，请更正",
                                "info",
                                logfile_only=True,
                            )
                            irregularity_count += 1
                    matched_negative_assessment = next(
                        (
                            i
                            for i in self.NEGATIVE_ASSESS
                            if i in line
                            and not line.startswith("正面情感评估：")
                            and not line.startswith("负面情感评估：")
                        ),
                        None,
                    )
                    if matched_negative_assessment:
                        negative_assessment_highest = max(
                            negative_assessment_highest,
                            self.NEGATIVE_ASSESS.index(
                                matched_negative_assessment
                            ),
                        )
                if (
                    negative_assessment_highest >= 0
                    and self.NEGATIVE_ASSESS[negative_assessment_highest]
                    != negative_assessment
                ):
                    print(
                        f"{self.color}{year}年{month}月事件记录文档{week_label}: 消极情感评估等级错误，本周出现的最高等级为{self.NEGATIVE_ASSESS[negative_assessment_highest]}，请更正"
                    )
                    log(
                        f"{year}年{month}月事件记录文档{week_label}: 消极情感评估等级错误，本周出现的最高等级为{self.NEGATIVE_ASSESS[negative_assessment_highest]}，请更正",
                        "info",
                        logfile_only=True,
                    )
                    irregularity_count += 1
        if possible_monthly_assessment and possible_monthly_assessment[
            0
        ].startswith("月度评估："):
            monthly_assessment = possible_monthly_assessment[0].split("：")[1]
            if monthly_assessment not in self.MONTHLY_JUDGMENT:
                print(
                    f"{self.color}{year}年{month}月事件记录文档: 月度评估内容无效，请更正"
                )
                log(
                    f"{year}年{month}月事件记录文档: 月度评估内容无效，请更正",
                    "info",
                    logfile_only=True,
                )
                irregularity_count += 1
        else:
            print(
                f"{self.color}{year}年{month}月事件记录文档: 缺少月度评估，但也可能是该月尚未结束，请留意"
            )
            log(
                f"{year}年{month}月事件记录文档: 缺少月度评估，但也可能是该月尚未结束，请留意",
                "info",
                logfile_only=True,
            )
            irregularity_count += 1
        return irregularity_count

    def _check(self, document: str):
        filename = os.path.basename(document)
        if filename.startswith("~$"):
            return 0
        doc = Document(document)
        year = os.path.basename(os.path.dirname(document))
        irregularity_count = 0
        if filename == "年度总结.docx":
            irregularity_count += self._check_annual_summary(
                doc.paragraphs, year
            )
        if filename.endswith("月.docx"):
            irregularity_count += self._check_event_record(
                doc.paragraphs, year, filename.split("月")[0]
            )
        return irregularity_count

    @staticmethod
    def _first_number(text: str, pattern: str) -> int:
        match = re.search(pattern, text)
        return int(match.group(1)) if match else 0

    @staticmethod
    def _split_period(text: str) -> tuple[str, str]:
        """把“《MyGO》时期（强）”拆成名称与强度；没有强度标注时强度为空"""
        matched = re.match(r"^(.*?)（(强[^）]*)）", text)
        if matched:
            return matched.group(1).strip(), matched.group(2)
        return text.strip(), ""

    def _period_section(
        self, paragraphs: list[str], markers: tuple[str, ...]
    ) -> tuple[int, str]:
        """定位“时期”统计段：返回段落下标与表头，找不到时下标为 -1"""
        for index, text in enumerate(paragraphs):
            if "个" in text and any(marker in text for marker in markers):
                return index, text
        return -1, ""

    def _period_counts(self, header: str) -> tuple[int, int, int]:
        """从表头解析总数、强、弱；旧版年度总结没有强弱之分时返回 0"""
        total_count = self._first_number(header, r"(\d+)个(?:常规|合称)“时期”")
        if not total_count:
            total_count = self._first_number(
                header, r"被称为“时期”的有(\d+)个"
            )
        total_count_strong = self._first_number(header, r"(\d+)个强“时期”")
        total_count_weak = self._first_number(header, r"(\d+)个弱“时期”")
        return total_count, total_count_strong, total_count_weak

    def _list_normal_periods(self, year: str, paragraphs: list[str]):
        start, header = self._period_section(
            paragraphs, ("常规“时期”", "被称为“时期”")
        )
        if start < 0:
            print(f"{self.color}{year}年的年度总结中没有找到常规“时期”的统计")
            log(
                f"{year}年的年度总结中没有找到常规“时期”的统计",
                "warning",
                logfile_only=True,
            )
            return
        recorded, total_count_strong, total_count_weak = self._period_counts(
            header
        )
        entries: list[tuple[str, str, str]] = []
        month = ""
        for text in paragraphs[start + 1 :]:
            if not text:
                break
            if text[0].isdigit():
                matched_month = re.search(r"(\d+)月", text)
                if matched_month:
                    month = matched_month.group(1)
                continue
            name, level = self._split_period(text.split("，")[0])
            if name:
                entries.append((month, name, level))
        detail = (
            f"（强{total_count_strong}个，弱{total_count_weak}个）"
            if total_count_strong or total_count_weak
            else ""
        )
        note = (
            "" if recorded == len(entries) else f"，年度总结记录为{recorded}个"
        )
        print(
            f"{self.color}{year}年常规“时期”共{len(entries)}个{detail}{note}："
        )
        log(
            f"{year}年常规“时期”共{len(entries)}个{detail}{note}",
            "info",
            logfile_only=True,
        )
        for month, name, level in entries:
            prefix = f"{month}月: " if month else ""
            label = f"（{level}）" if level else ""
            print(f"{self.color}  {prefix}{name}{label}")
            log(
                f"{year}年常规“时期”: {prefix}{name}{label}",
                "info",
                logfile_only=True,
            )

    def _list_combined_periods(self, year: str, paragraphs: list[str]):
        start, header = self._period_section(paragraphs, ("合称“时期”",))
        if start < 0:
            print(f"{self.color}{year}年的年度总结中没有找到合称“时期”的统计")
            log(
                f"{year}年的年度总结中没有找到合称“时期”的统计",
                "warning",
                logfile_only=True,
            )
            return
        recorded, total_count_strong, total_count_weak = self._period_counts(
            header
        )
        entries: list[tuple[str, str, str]] = []
        for text in paragraphs[start + 1 :]:
            if not text:
                break
            matched_range = re.match(r"^(\d+~\d+月)", text)
            if not matched_range:
                continue
            months = matched_range.group(1)
            rest = text[len(months) :].lstrip("：: ")
            if rest.startswith("合称为"):
                # 2023 及更早的写法：1~6月合称为“初三时期”
                name = rest[len("合称为") :].strip("“” ")
                level = ""
            else:
                name, level = self._split_period(rest.split("，")[0])
            if name:
                entries.append((months, name, level))
        detail = (
            f"（强{total_count_strong}个，弱{total_count_weak}个）"
            if total_count_strong or total_count_weak
            else ""
        )
        note = (
            "" if recorded == len(entries) else f"，年度总结记录为{recorded}个"
        )
        print(
            f"{self.color}{year}年合称“时期”共{len(entries)}个{detail}{note}："
        )
        log(
            f"{year}年合称“时期”共{len(entries)}个{detail}{note}",
            "info",
            logfile_only=True,
        )
        for months, name, level in entries:
            label = f"（{level}）" if level else ""
            print(f"{self.color}  {months}: {name}{label}")
            log(
                f"{year}年合称“时期”: {months}: {name}{label}",
                "info",
                logfile_only=True,
            )

    def do_periods(self, args: str):
        """
        列出年度总结中的“时期”名称。

        语法：periods <year> [normal | combined] [/?]
            year        年度总结所属的年份。
            normal      只列出常规“时期”。
            combined    只列出合称“时期”。
            /?          显示此帮助文档。
        """
        parts = args.split()
        if not parts or parts[0] == "/?":
            print(self.color + self.do_periods.__doc__)
            return
        year = parts[0]
        kind = parts[1] if len(parts) > 1 else ""
        if kind not in ("", "normal", "combined"):
            print(self.color + self.do_periods.__doc__)
            return
        document_path = os.path.join(ftfpath, year, "年度总结.docx")
        if not os.path.exists(document_path):
            print(f"{self.color}未找到{year}年的年度总结")
            log(f"未找到{year}年的年度总结", "warning", logfile_only=True)
            return
        paragraphs = [
            p.text.strip() for p in Document(document_path).paragraphs
        ]
        if kind in ("", "normal"):
            self._list_normal_periods(year, paragraphs)
        if kind in ("", "combined"):
            self._list_combined_periods(year, paragraphs)

    def complete_periods(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if line.startswith("periods "):
            if " " in line[len("periods ") :]:
                return [
                    i for i in ("normal", "combined") if i.startswith(text)
                ]
            return [i for i in self.YEARS if i.startswith(text)]
        return []

    def _new_things_section(self, paragraphs: list[str]) -> tuple[int, str]:
        """定位新事物统计段：返回段落下标与表头，找不到时下标为 -1"""
        for index, text in enumerate(paragraphs):
            if "年共有" in text and "新事物（或重大事件）" in text:
                return index, text
        return -1, ""

    def _new_things_groups(
        self, paragraphs: list[str], start: int
    ) -> list[tuple[str, int, list[str]]]:
        """从统计段之后读取按月份分组的新事物，遇到空段落时停止"""
        groups: list[tuple[str, int, list[str]]] = []
        month = ""
        recorded = 0
        entries: list[str] = []
        for text in paragraphs[start + 1 :]:
            if not text:
                break
            matched_month = re.match(r"^(\d{1,2})月（共(\d+)个）[：:]?$", text)
            if matched_month:
                if month:
                    groups.append((month, recorded, entries))
                month = matched_month.group(1)
                recorded = int(matched_month.group(2))
                entries = []
                continue
            if month:
                entries.append(text)
        if month:
            groups.append((month, recorded, entries))
        return groups

    def _list_new_things(
        self, year: str, paragraphs: list[str], month: str = ""
    ):
        """打印新事物列表；指定月份时只打印该月"""
        start, header = self._new_things_section(paragraphs)
        if start < 0:
            print(
                f"{self.color}{year}年的年度总结中没有找到新事物（或重大事件）的统计"
            )
            log(
                f"{year}年的年度总结中没有找到新事物（或重大事件）的统计",
                "warning",
                logfile_only=True,
            )
            return
        groups = self._new_things_groups(paragraphs, start)
        if month:
            groups = [group for group in groups if group[0] == month]
            if not groups:
                print(
                    f"{self.color}{year}年的年度总结中没有找到{month}月的新事物（或重大事件）"
                )
                log(
                    f"{year}年的年度总结中没有找到{month}月的新事物（或重大事件）",
                    "warning",
                    logfile_only=True,
                )
                return
        item_count = sum(len(entries) for _, _, entries in groups)
        if month:
            recorded = groups[0][1]
            label = f"{year}年{month}月"
        else:
            recorded = self._first_number(
                header, r"(\d+)个新事物（或重大事件）"
            )
            label = f"{year}年"
        note = (
            "" if recorded == item_count else f"，年度总结记录为{recorded}个"
        )
        print(
            f"{self.color}{label}新事物（或重大事件）共{item_count}个{note}："
        )
        log(
            f"{label}新事物（或重大事件）共{item_count}个{note}",
            "info",
            logfile_only=True,
        )
        for month_name, month_recorded, entries in groups:
            month_note = (
                ""
                if month_recorded == len(entries)
                else f"，记录为{month_recorded}个"
            )
            print(
                f"{self.color}  {month_name}月"
                f"（共{len(entries)}个）{month_note}："
            )
            log(
                f"{label}新事物（或重大事件）: {month_name}月"
                f"（共{len(entries)}个）{month_note}",
                "info",
                logfile_only=True,
            )
            for entry in entries:
                print(f"{self.color}    {entry}")
                log(
                    f"{label}新事物（或重大事件）: {month_name}月: {entry}",
                    "info",
                    logfile_only=True,
                )

    def do_newthings(self, args: str):
        """
        列出年度总结中的新事物（或重大事件）名称。

        语法：newthings <year> [month] [/?]
            year        年度总结所属的年份。
            month       只列出该月的新事物（1~12），省略时列出全年。
            /?          显示此帮助文档。
        """
        parts = args.split()
        if not parts or parts[0] == "/?":
            print(self.color + self.do_newthings.__doc__)
            return
        year = parts[0]
        month = parts[1] if len(parts) > 1 else ""
        if month:
            if not month.isdigit() or not 1 <= int(month) <= 12:
                print(self.color + self.do_newthings.__doc__)
                return
            month = str(int(month))
        document_path = os.path.join(ftfpath, year, "年度总结.docx")
        if not os.path.exists(document_path):
            print(f"{self.color}未找到{year}年的年度总结")
            log(f"未找到{year}年的年度总结", "warning", logfile_only=True)
            return
        paragraphs = [
            p.text.strip() for p in Document(document_path).paragraphs
        ]
        self._list_new_things(year, paragraphs, month)

    def complete_newthings(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if line.startswith("newthings "):
            rest = line.removeprefix("newthings ")
            if " " in rest:
                return [
                    str(i) for i in range(1, 13) if str(i).startswith(text)
                ]
            return [i for i in self.YEARS if i.startswith(text)]
        return []

    def do_check(self, args: str):
        """
        检查事件记录文档及年度总结的格式规范性。

        语法：check <years> [/?]
            years   指定要检查的年份范围，可填多个，使用空格分隔。
                    也可使用“~”表示范围，如“2023~2026”表示检查2023年到2026年（包含2023年和2026年）的文档。
                    键入“*”表示检查所有文档。
            /?      显示此帮助文档。

        注：由于2023年的文档处于早期阶段，并未统一格式，因此不会检查2023年的文档。
        跨月或跨年事件会结合相邻月份文档判断，某月文档中没有跨月或跨年事件不一定是错误。
        """
        if args.split(" ")[0] == "/?" or args == "":
            print(self.color + self.do_check.__doc__)
            return
        years = args.split(" ")
        if years[0] == "*":
            years = self.YEARS[1:]
        else:
            deduplicated_year = set()
            for year in years:
                if "~" in year:
                    start_year, end_year = year.split("~")
                    if not start_year.isdigit() or not end_year.isdigit():
                        print(f"{self.color}无效的年份范围: {year}")
                        log(
                            f"无效的年份范围: {year}",
                            "warning",
                            logfile_only=True,
                        )
                        years.remove(year)
                        continue
                    start_year, end_year = int(start_year), int(end_year)
                    if start_year > end_year:
                        print(
                            f"{self.color}无效的年份范围: {year}（起始年份大于结束年份）"
                        )
                        log(
                            f"无效的年份范围: {year}（起始年份大于结束年份）",
                            "warning",
                            logfile_only=True,
                        )
                        years.remove(year)
                        continue
                    deduplicated_year.update(
                        str(i) for i in range(start_year, end_year + 1)
                    )
                else:
                    if not year.isdigit():
                        print(f"{self.color}无效的年份: {year}")
                        log(
                            f"无效的年份: {year}", "warning", logfile_only=True
                        )
                        continue
                    deduplicated_year.add(year)
            years = natsorted(deduplicated_year)
            if "2023" in years:
                print(
                    self.color
                    + "通常不会检查2023年的文档，具体原因参见帮助文档。"
                )
                log(
                    "通常不会检查2023年的文档，具体原因参见帮助文档。",
                    "info",
                    logfile_only=True,
                )
                years.remove("2023")
            if len(years) == 0:
                print(self.color + "未指定有效的年份，检查已取消。")
                log(
                    "未指定有效的年份，检查已取消。",
                    "warning",
                    logfile_only=True,
                )
                return
        irregularity_count = 0
        for year in years:
            docments_path = os.path.join(ftfpath, year)
            for document in natsorted(glob(f"{docments_path}\\*.docx")):
                irregularity_count += self._check(document)
            irregularity_count += self._check_cross_span_continuity(year)
            irregularity_count += self._check_week_number_continuity(year)
        print(
            f"{self.color}对{', '.join(years)}年文档的格式检查已完成，共发现{irregularity_count}项不规范或疑似不规范处"
        )
        log(
            f"对{', '.join(years)}年文档的格式检查已完成，共发现{irregularity_count}项不规范或疑似不规范处",
            "info",
            logfile_only=True,
        )
        print(
            self.color
            + "注意: 检查仅针对格式规范性，对于统计等数值部分的正确性并不进行判断"
        )
        log(
            "注意: 检查仅针对格式规范性，对于统计等数值部分的正确性并不进行判断",
            "info",
            logfile_only=True,
        )

    def complete_check(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if line.startswith("check "):
            return [i for i in self.YEARS if i.startswith(text)]
        return []

    def do_calculate(self, args: str):
        """
        计算“时期”的强度。

        语法：calculate [strong <count>] [weak <count>] [scattered <coefficient>] start <time> end <time>/now [/?]
            strong <count>              强定位物的数量。
            weak <count>                弱定位物的数量。
            scattered <coefficient>     若为分散性“时期”，指定的分散系数，否则默认为1。
            start <month>               “时期”记录起算时间，格式为“年份/月份”，例如“2025/1”。
            end <month>/now             指定结束时间，或键入“now”以选择当前时间。
            /?                          显示此帮助文档。

        注：以上输入参数的顺序可以任意调整，但起算时间必须早于结束时间。
        """
        if args.split(" ")[0] == "/?" or args == "":
            print(self.color + self.do_calculate.__doc__)
            return
        parts = args.split(" ")
        if "start" not in parts or "end" not in parts:
            print(self.color + self.do_calculate.__doc__)
            return
        start_index = parts.index("start")
        end_index = parts.index("end")
        if start_index > end_index:
            print(self.color + self.do_calculate.__doc__)
            return
        start_time = parts[start_index + 1]
        end_time = parts[end_index + 1]
        strong_count = (
            int(parts[parts.index("strong") + 1]) if "strong" in parts else 0
        )
        weak_count = (
            int(parts[parts.index("weak") + 1]) if "weak" in parts else 0
        )
        scattered_coefficient = (
            int(parts[parts.index("scattered") + 1])
            if "scattered" in parts
            else 1
        )
        start_year, start_month = map(int, start_time.split("/"))
        if end_time == "now":
            now = datetime.datetime.now()
            end_year, end_month = now.year, now.month
            end_time = f"{end_year}/{end_month}"
        else:
            end_year, end_month = map(int, end_time.split("/"))
        if (start_year > end_year) or (
            start_year == end_year and start_month > end_month
        ):
            print(self.color + "结束时间必须晚于起算时间")
            log("结束时间必须晚于起算时间", "warning", logfile_only=True)
            return
        interval_months = (end_year - start_year) * 12 + (
            end_month - start_month
        )
        total_items = strong_count + weak_count
        total_strength = strong_count * 2 + weak_count * 1
        intensity = (
            (total_items * total_strength) / scattered_coefficient
        ) * math.exp(-0.1 * interval_months)
        print(
            f"{self.color}从{start_time}到{end_time}，间隔{interval_months}个月"
        )
        print(f"{self.color}强定位物数量: {strong_count}")
        print(f"{self.color}弱定位物数量: {weak_count}")
        print(f"{self.color}分散系数: {scattered_coefficient}")
        print(f"{self.color}计算得到的“时期”强度为: {intensity:.2f}夕")
        log(
            f"计算得到的“时期”强度为: {intensity:.2f}夕",
            "info",
            logfile_only=True,
        )

    def complete_calculate(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        options = ["strong", "weak", "scattered", "start", "end"]
        parts = line.split(" ")
        if len(parts) > 1:
            if parts[-1] in options:
                return []
            elif parts[-2] == "start":
                if "/" in text:
                    parts = text.split("/")
                    if len(parts) == 2:
                        year_part, month_part = parts
                        if year_part in self.YEARS or any(
                            y.startswith(year_part) for y in self.YEARS
                        ):
                            months = [str(i) for i in range(1, 13)]
                            completions = [
                                f"{year_part}/{m}"
                                for m in months
                                if m.startswith(month_part)
                            ]
                            return completions
                    return []
                else:
                    year_completions = [
                        y for y in self.YEARS if y.startswith(text)
                    ]
                    return [f"{y}/" for y in year_completions]
            elif parts[-2] == "end":
                if "/" in text:
                    parts = text.split("/")
                    if len(parts) == 2:
                        year_part, month_part = parts
                        if year_part in self.YEARS or any(
                            y.startswith(year_part) for y in self.YEARS
                        ):
                            months = [str(i) for i in range(1, 13)]
                            completions = [
                                f"{year_part}/{m}"
                                for m in months
                                if m.startswith(month_part)
                            ]
                            return completions
                    return []
                else:
                    if text.startswith("n"):
                        return ["now"]
                    year_completions = [
                        f"{y}/" for y in self.YEARS if y.startswith(text)
                    ] + ["now"]
                    return [y for y in year_completions if y.startswith(text)]
            else:
                return [i for i in options if i.startswith(parts[-1])]
        else:
            return options


FOUNDER_HASH = b"$2b$12$aI7vpFUGDjIk0wKLXYSTE./UHK3TDZlH9/XMF7Jbf5dLx5pfEntUi"


def check_founder_key(answer: str) -> bool:
    """校验创始人密钥（《朝花夕拾协议》的宗旨），命令行与 API 共用"""
    if not answer:
        return False
    try:
        return bcrypt.checkpw(answer.encode(), FOUNDER_HASH)
    except ValueError:
        return False


def help_ftf():
    FTFCmd.cipher = getpass.getpass("《朝花夕拾协议》的宗旨是？")
    if not check_founder_key(FTFCmd.cipher):
        return
    for i in range(2):
        os.system("color 0c")
        sleep(0.1)
        os.system("color 0a")
        sleep(0.1)
    sleep(2)
    raise AdminMode()


class FTFAdminCmd(FTFCmd):
    prompt = "[FTF ADMIN] "

    def __init__(self, completekey="tab", stdin=None, stdout=None):
        super().__init__(completekey, stdin, stdout)
        self.color = Fore.LIGHTRED_EX

    @staticmethod
    def _founder_only(line: str) -> bool:
        """判断命令是否仅在创始人模式中提供"""
        parts = line.strip().split()
        if not parts:
            return False
        handler = "do_" + parts[0]
        return handler in FTFAdminCmd.__dict__ and not hasattr(FTFCmd, handler)

    def onecmd(self, line: str) -> bool:
        if line == "" or line.isspace():
            return
        if not self._founder_only(line):
            os.system("color 0c")
            return super().onecmd(line)
        c = choice(
            "YN",
            Fore.LIGHTYELLOW_EX
            + "协议创始人，请牢记您的命令一旦执行便无法撤回，您确定要执行此命令吗",
        )
        if c == 2:
            return
        os.system("color 0c")
        return super().onecmd(line)

    def do_exit(self, args: str):
        """
        退出《朝花夕拾协议》命令行。

        语法：exit [/?]
            无参数  退出《朝花夕拾协议》命令行。
            /?      显示此帮助文档。
        """
        if args.split(" ")[0] == "/?":
            print(self.color + self.do_exit.__doc__)
            return
        os.system("color 0a")
        raise CommandLineExit()

    def do_dellog(self, args: str):
        """
        删除日志文件。

        语法：dellog <logname/*> [/?]
            logname     指定删除的日志文件的名称。
            *           表示所有日志文件。
            /?          显示此帮助文档。
        """
        if args.split(" ")[0] == "/?" or args == "":
            print(self.color + self.do_dellog.__doc__)
            return
        logname = args
        if logname == "*":
            for i in glob("logs\\*.log"):
                try:
                    os.remove(i)
                except PermissionError:
                    pass
                print(f"{self.color}已删除{i}")
                log(f"已删除{i}", "info", logfile_only=True)
        else:
            if not os.path.exists(f"logs\\{logname}.log"):
                print(f"{self.color}未找到{logname}的日志文件")
                log(f"未找到{logname}的日志文件", "warning", logfile_only=True)
                return
            try:
                os.remove(f"logs\\{logname}.log")
            except PermissionError:
                print(f"{self.color}无法删除{logname}.log，请确保文件未被占用")
                log(
                    f"无法删除{logname}.log，请确保文件未被占用",
                    "warning",
                    logfile_only=True,
                )
                return
            print(f"{self.color}已删除{logname}.log")
            log(f"已删除{logname}.log", "info", logfile_only=True)

    def complete_dellog(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if line.startswith("dellog "):
            return [
                i.replace("logs\\", "").replace(".log", "")
                for i in glob("logs\\*.log")
                if i.replace("logs\\", "").replace(".log", "").startswith(text)
            ]
        return []

    CLOUD_API = "https://docs.qq.com/openapi/drive/v2"
    CLOUD_DOC_API = "https://docs.qq.com/openapi/doc/v3"

    def _access_token_status(self) -> tuple[str, bool]:
        """返回腾讯文档 access_token 的提醒信息与是否已过期"""
        expiry = access_token_expiry()
        if expiry is None:
            return "", False
        remaining = (expiry - datetime.datetime.now()).total_seconds()
        if remaining <= 0:
            return (
                f"腾讯文档 access_token 已于{expiry:%Y-%m-%d %H:%M}过期，"
                "请更新 config.ini 的 [Docs] access_token 并重启终端",
                True,
            )
        if remaining <= ACCESS_TOKEN_WARNING_DAYS * 86400:
            return (
                f"腾讯文档 access_token 将于{expiry:%Y-%m-%d %H:%M}过期，"
                "请及时更新 config.ini 的 [Docs] access_token 并重启终端",
                False,
            )
        return "", False

    def _warn_access_token(self) -> bool:
        """检查 access_token 是否过期或即将过期；已过期时返回 True"""
        message, expired = self._access_token_status()
        if message:
            print(f"{self.color}{message}")
            log(message, "warning", logfile_only=True)
        return expired

    def _cloud_headers(self) -> dict:
        return {
            "Access-Token": access_token,
            "Client-Id": client_id,
            "Open-Id": access_token_open_id(),
            "Accept": "application/json",
        }

    @staticmethod
    def _check_cloud_result(result: dict) -> None:
        """检查腾讯文档接口返回码，失败时抛出异常"""
        if result.get("ret") == 0:
            return
        message = (
            f"接口返回错误（ret={result.get('ret')}）: {result.get('msg')}"
        )
        if result.get("ret") == 10303:
            message += (
                "；Open-Id 与 Access-Token 不匹配，"
                "请更新 config.ini 的 [Docs] access_token"
            )
        raise Exception(message)

    def _cloud_list_folder(self, folder_id: str | None = None) -> list[dict]:
        url = f"{self.CLOUD_API}/folders"
        if folder_id:
            url += f"/{folder_id}"
        items = []
        start = 0
        while True:
            response = requests.get(
                url,
                headers=self._cloud_headers(),
                params={"start": start, "limit": 50},
            )
            response.raise_for_status()
            result = response.json()
            self._check_cloud_result(result)
            data = result.get("data") or {}
            items.extend(data.get("list") or [])
            next_start = data.get("next") or 0
            if not next_start or next_start == start:
                break
            start = next_start
        return items

    def _cloud_find_folder(
        self, parent_id: str | None, title: str
    ) -> str | None:
        for item in self._cloud_list_folder(parent_id):
            if item.get("type") == "folder" and item.get("title") == title:
                return item.get("ID")
        return None

    def do_listfiles(self, args: str):
        """
        列出《朝花夕拾协议》指定年份的云端文件。

        语法：listfiles <year> [/?]
            year    指定要列出文件的年份。
            /?      显示此帮助文档。
        """
        if args.split(" ")[0] == "/?" or args == "":
            print(self.color + self.do_listfiles.__doc__)
            return
        year = args.split(" ")[0]
        if year not in self.YEARS:
            print(f"{self.color}无效的年份: {year}")
            log(f"无效的年份: {year}", "warning", logfile_only=True)
            return
        if self._warn_access_token():
            return
        root_title = os.path.basename(ftfpath)
        try:
            root_id = self._cloud_find_folder(None, root_title)
            if root_id is None:
                print(
                    f"{self.color}未在腾讯文档云端找到《朝花夕拾协议》根目录“{root_title}”"
                )
                log(
                    f"未在腾讯文档云端找到《朝花夕拾协议》根目录“{root_title}”",
                    "warning",
                    logfile_only=True,
                )
                return
            year_id = self._cloud_find_folder(root_id, year)
            if year_id is None:
                print(f"{self.color}未在腾讯文档云端找到{year}年文件夹")
                log(
                    f"未在腾讯文档云端找到{year}年文件夹",
                    "warning",
                    logfile_only=True,
                )
                return
            files = natsorted(
                (
                    i
                    for i in self._cloud_list_folder(year_id)
                    if i.get("type") != "folder"
                ),
                key=lambda i: i.get("title", ""),
            )
        except Exception as e:
            print(f"{self.color}访问腾讯文档云端失败: {e}")
            log(f"访问腾讯文档云端失败: {e}", "error", logfile_only=True)
            return
        if not files:
            print(f"{self.color}{year}年文件夹中没有云端文件")
            log(f"{year}年文件夹中没有云端文件", "info", logfile_only=True)
            return
        name_width = max(
            [display_width("文件名称")]
            + [display_width(i.get("title", "")) for i in files]
        )
        id_width = max(
            [display_width("文件ID")]
            + [display_width(i.get("ID", "")) for i in files]
        )
        header = f"{pad('文件名称', name_width)}  {pad('文件ID', id_width)}"
        print(self.color + header)
        print(self.color + "-" * display_width(header))
        log(header, "info", logfile_only=True)
        for item in files:
            line = f"{pad(item.get('title', ''), name_width)}  {pad(item.get('ID', ''), id_width)}"
            print(self.color + line)
            log(line, "info", logfile_only=True)
        print(f"{self.color}共列出{year}年的{len(files)}个云端文件")
        log(
            f"共列出{year}年的{len(files)}个云端文件",
            "info",
            logfile_only=True,
        )

    def complete_listfiles(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if line.startswith("listfiles "):
            return [i for i in self.YEARS if i.startswith(text)]
        return []

    def _cloud_document_paragraphs(self, file_id: str) -> list[str]:
        """读取云端文档正文段落，仅保留正文与表格中的文字"""
        url = f"{self.CLOUD_DOC_API}/{file_id}"
        response = requests.get(url, headers=self._cloud_headers())
        response.raise_for_status()
        result = response.json()
        document = result.get("document")
        if not isinstance(document, dict):
            message = (
                result.get("msg")
                or result.get("message")
                or "接口未返回文档内容"
            )
            raise Exception(f"读取云端文档内容失败: {message}")

        skipped = {
            "TextBox",
            "Header",
            "Footer",
            "Comment",
            "Footnote",
            "Endnote",
        }

        def is_field_code(node: dict) -> bool:
            meta = node.get("meta")
            if not isinstance(meta, dict):
                return False
            field = meta.get("field")
            return isinstance(field, dict) and field.get("type") == "code"

        def collect_text(node: dict, parts: list[str]) -> None:
            if is_field_code(node):
                return
            text = node.get("text")
            if isinstance(text, str):
                parts.append(text)
            for child in node.get("children") or []:
                if (
                    isinstance(child, dict)
                    and child.get("type") not in skipped
                    and child.get("type") != "Paragraph"
                ):
                    collect_text(child, parts)

        def collect_paragraphs(node: dict, paragraphs: list[str]) -> None:
            if node.get("type") in skipped:
                return
            if node.get("type") == "Paragraph":
                parts = []
                collect_text(node, parts)
                paragraphs.append("".join(parts))
                return
            for child in node.get("children") or []:
                if isinstance(child, dict):
                    collect_paragraphs(child, paragraphs)

        paragraphs: list[str] = []
        main_story = next(
            (
                child
                for child in document.get("children") or []
                if isinstance(child, dict) and child.get("type") == "MainStory"
            ),
            document,
        )
        collect_paragraphs(main_story, paragraphs)
        return paragraphs

    def _local_document_paragraphs(self, path: str) -> list[str]:
        """读取本地文档正文段落，包含表格中的文字"""
        document = Document(path)
        paragraphs = []
        for child in document.element.body.iterchildren():
            if child.tag == qn("w:p"):
                paragraphs.append(Paragraph(child, document).text)
            elif child.tag == qn("w:tbl"):
                for paragraph in child.iter(qn("w:p")):
                    paragraphs.append(Paragraph(paragraph, document).text)
        return paragraphs

    @staticmethod
    def _normalize_paragraphs(paragraphs: list[str]) -> list[str]:
        """去除段落首尾空白并忽略空段落"""
        normalized = []
        for text in paragraphs:
            if not isinstance(text, str):
                continue
            text = text.replace("\u00a0", " ").strip()
            if text:
                normalized.append(text)
        return normalized

    @staticmethod
    def _paragraph_range(start: int, end: int) -> str:
        """把段落切片转换为带段落号的文字"""
        if end - start == 1:
            return f"第{start + 1}段"
        return f"第{start + 1}-{end}段"

    @staticmethod
    def _content_diff(local: list[str], cloud: list[str]) -> list[str]:
        """返回带段落号的正文差异"""
        lines = [f"本地{len(local)}段，云端{len(cloud)}段"]
        matcher = difflib.SequenceMatcher(None, local, cloud)
        for tag, i1, i2, j1, j2 in matcher.get_opcodes():
            if tag == "equal":
                continue
            if tag == "replace" and i2 - i1 == j2 - j1:
                for offset in range(i2 - i1):
                    lines.append(f"第{i1 + offset + 1}段")
                    lines.append(f"  - 本地：{local[i1 + offset]}")
                    lines.append(f"  + 云端：{cloud[j1 + offset]}")
            elif tag == "replace":
                lines.append(
                    f"{FTFAdminCmd._paragraph_range(i1, i2)}（本地） / "
                    f"{FTFAdminCmd._paragraph_range(j1, j2)}（云端）"
                )
                for text in local[i1:i2]:
                    lines.append(f"  - 本地：{text}")
                for text in cloud[j1:j2]:
                    lines.append(f"  + 云端：{text}")
            elif tag == "delete":
                for index in range(i1, i2):
                    lines.append(f"第{index + 1}段（本地独有）")
                    lines.append(f"  - 本地：{local[index]}")
            else:
                for index in range(j1, j2):
                    lines.append(f"第{index + 1}段（云端新增）")
                    lines.append(f"  + 云端：{cloud[index]}")
        return lines

    def _verify_documents(
        self, cloud_files: dict[str, dict], local_files: dict[str, str]
    ) -> tuple[list[tuple[str, str]], dict[str, list[str]], list[str]]:
        """比较云端与本地文档正文，返回差异、详情与错误"""
        differences = []
        details = {}
        errors = []
        for title in natsorted(set(cloud_files) | set(local_files)):
            cloud_item = cloud_files.get(title)
            local_path = local_files.get(title)
            if local_path is None:
                differences.append((title, "云端新增（本地无）"))
                continue
            if cloud_item is None:
                differences.append((title, "本地新增（云端无）"))
                continue
            try:
                local_paragraphs = self._normalize_paragraphs(
                    self._local_document_paragraphs(local_path)
                )
                cloud_paragraphs = self._normalize_paragraphs(
                    self._cloud_document_paragraphs(cloud_item["ID"])
                )
            except Exception as e:
                errors.append(f"{title}: 读取正文失败: {e}")
                continue
            if local_paragraphs == cloud_paragraphs:
                continue
            differences.append((title, "正文不一致"))
            details[title] = self._content_diff(
                local_paragraphs, cloud_paragraphs
            )
        return differences, details, errors

    def _report_verify(
        self,
        label: str,
        differences: list[tuple[str, str]],
        details: dict[str, list[str]],
        errors: list[str],
        show_detail: bool,
    ) -> None:
        """输出正文校验结果"""
        if differences:
            message = (
                f"{label}云端文件与本地文件正文校验发现"
                f"{len(differences)}个文档有差异"
            )
            print(f"{self.color}{message}")
            log(message, "warning", logfile_only=True)
            for title, summary in differences:
                print(f"{self.color}- {title}: {summary}")
                log(f"- {title}: {summary}", "info", logfile_only=True)
                if show_detail and title in details:
                    for line in details[title]:
                        print(f"{self.color}  {line}")
                        log(f"  {line}", "info", logfile_only=True)
        else:
            message = f"{label}云端文件与本地文件正文校验完成，未发现差异"
            print(f"{self.color}{message}")
            log(message, "info", logfile_only=True)
        if errors:
            message = (
                f"有{len(errors)}个文档正文读取失败，" "本次正文校验结果不完整"
            )
            print(f"{self.color}{message}")
            log(message, "warning", logfile_only=True)
            for error in errors:
                print(f"{self.color}- {error}")
                log(f"- {error}", "warning", logfile_only=True)

    def do_verify(self, args: str):
        """
        校验《朝花夕拾协议》云端文件与本地文件正文是否一致。

        语法：verify <year>[/<document>] [/detail] [/?]
            year                   指定要校验的年份。
            year/<month>           只校验该月文档，例如 2026/6。
            year/annual_summary    只校验该年度总结，例如 2026/annual_summary。
            /detail                显示每篇文档的具体段落差异。
            /?                     显示此帮助文档。

        说明：正文比较调用腾讯文档 doc/v3 接口，只比较正文和表格文字；图片、样式、批注、页眉页脚不参与比较。
        """
        tokens = args.split()
        if not tokens or "/?" in tokens:
            print(self.color + self.do_verify.__doc__)
            return
        scope = tokens[0]
        flags = set(tokens[1:])
        unknown = flags - {"/detail"}
        if unknown:
            print(f"{self.color}无效的参数: {' '.join(natsorted(unknown))}")
            return
        show_detail = "/detail" in flags
        parts = scope.split("/")
        if len(parts) > 2 or not parts[0]:
            print(f"{self.color}无效的文档范围: {scope}")
            return
        year = parts[0]
        if year not in self.YEARS:
            print(f"{self.color}无效的年份: {year}")
            log(f"无效的年份: {year}", "warning", logfile_only=True)
            return
        target = None
        if len(parts) == 2:
            part = parts[1]
            if part == "annual_summary":
                target = "年度总结"
            elif part.isdigit() and 1 <= int(part) <= 12:
                target = f"{int(part)}月"
            else:
                print(f"{self.color}无效的文档范围: {scope}")
                return
        if target is None:
            label = f"{year}年"
        elif target == "年度总结":
            label = f"{year}年年度总结"
        else:
            label = f"{year}年{target}"
        if self._warn_access_token():
            return
        root_title = os.path.basename(ftfpath)
        try:
            root_id = self._cloud_find_folder(None, root_title)
            if root_id is None:
                print(
                    f"{self.color}未在腾讯文档云端找到《朝花夕拾协议》根目录“{root_title}”"
                )
                log(
                    f"未在腾讯文档云端找到《朝花夕拾协议》根目录“{root_title}”",
                    "warning",
                    logfile_only=True,
                )
                return
            year_id = self._cloud_find_folder(root_id, year)
            if year_id is None:
                print(f"{self.color}未在腾讯文档云端找到{year}年文件夹")
                log(
                    f"未在腾讯文档云端找到{year}年文件夹",
                    "warning",
                    logfile_only=True,
                )
                return
            cloud_files = {
                i.get("title"): i
                for i in self._cloud_list_folder(year_id)
                if i.get("type") != "folder"
            }
        except Exception as e:
            print(f"{self.color}访问腾讯文档云端失败: {e}")
            log(f"访问腾讯文档云端失败: {e}", "error", logfile_only=True)
            return
        local_files = {}
        for path in glob(os.path.join(ftfpath, year, "*.docx")):
            name = os.path.basename(path)
            if name.startswith("~$"):
                continue
            local_files[os.path.splitext(name)[0]] = path

        if target:
            cloud_files = {
                title: item
                for title, item in cloud_files.items()
                if title == target
            }
            local_files = {
                title: path
                for title, path in local_files.items()
                if title == target
            }
            if not cloud_files and not local_files:
                message = f"{label}在本地与云端均不存在"
                print(f"{self.color}{message}")
                log(message, "warning", logfile_only=True)
                return

        differences, details, errors = self._verify_documents(
            cloud_files, local_files
        )
        self._report_verify(label, differences, details, errors, show_detail)

    def complete_verify(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        if not line.startswith("verify "):
            return []
        if text.startswith("/"):
            return [i for i in ["/detail", "/?"] if i.startswith(text)]
        if "/" in text:
            year_part = text.split("/")[0]
            if year_part not in self.YEARS:
                return []
            months = [f"{year_part}/{i}" for i in range(1, 13)]
            return [
                i
                for i in months + [f"{year_part}/annual_summary"]
                if i.startswith(text)
            ]
        return [i for i in self.YEARS if i.startswith(text)]

    def _cloud_create_folder(
        self, title: str, parent_id: str | None = None
    ) -> str | None:
        url = f"{self.CLOUD_API}/folders"
        headers = self._cloud_headers()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
        data = {"title": title}
        if parent_id:
            data["parentfolderID"] = parent_id
        response = requests.post(url, headers=headers, data=data)
        response.raise_for_status()
        result = response.json()
        self._check_cloud_result(result)
        return (result.get("data") or {}).get("ID")

    def _cloud_delete_file(self, file_id: str) -> None:
        url = f"{self.CLOUD_API}/files/{file_id}"
        response = requests.delete(
            url, headers=self._cloud_headers(), params={"recoverable": 1}
        )
        response.raise_for_status()
        result = response.json()
        self._check_cloud_result(result)

    def _cloud_md5(self, path: str) -> str:
        digest = hashlib.md5()
        with open(path, "rb") as f:
            while chunk := f.read(8192):
                digest.update(chunk)
        return digest.hexdigest()

    def _cloud_pre_import(
        self, file_md5: str, file_name: str, file_size: int
    ) -> dict:
        url = f"{self.CLOUD_API}/files/upload"
        headers = self._cloud_headers()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
        response = requests.post(
            url,
            headers=headers,
            data={
                "fileMD5": file_md5,
                "fileName": file_name,
                "fileSize": file_size,
            },
        )
        response.raise_for_status()
        result = response.json()
        self._check_cloud_result(result)
        return result.get("data") or {}

    def _cloud_put_cos(
        self, path: str, cos_put_url: str, custom_header: dict | None = None
    ) -> None:
        headers = custom_header or {
            "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        }
        with open(path, "rb") as f:
            response = requests.put(cos_put_url, headers=headers, data=f)
        response.raise_for_status()

    def _cloud_async_import(
        self,
        file_md5: str,
        file_name: str,
        cos_file_key: str,
        parent_id: str | None = None,
    ) -> str | None:
        url = f"{self.CLOUD_API}/files/async-import"
        headers = self._cloud_headers()
        headers["Content-Type"] = "application/x-www-form-urlencoded"
        data = {
            "fileMD5": file_md5,
            "fileName": file_name,
            "COSFileKey": cos_file_key,
        }
        if parent_id:
            data["parentfolderID"] = parent_id
        response = requests.post(url, headers=headers, data=data)
        response.raise_for_status()
        result = response.json()
        self._check_cloud_result(result)
        return (result.get("data") or {}).get("progressQueryID")

    def _cloud_import_progress(self, progress_query_id: str) -> dict:
        url = f"{self.CLOUD_API}/files/import-progress"
        for _ in range(120):
            response = requests.get(
                url,
                headers=self._cloud_headers(),
                params={"progressQueryID": progress_query_id},
            )
            response.raise_for_status()
            result = response.json()
            self._check_cloud_result(result)
            data = result.get("data") or {}
            if data.get("ID") and data.get("progress") == 100:
                return data
            sleep(1)
        raise Exception("查询导入进度超时")

    def _upload_local_document(
        self,
        document: str,
        local_path: str,
        year_id: str,
    ) -> bool:
        """上传单个本地文档到指定的云端年份文件夹"""
        try:
            file_md5 = self._cloud_md5(local_path)
            file_name = os.path.basename(local_path)
            pre_import = self._cloud_pre_import(
                file_md5, file_name, os.path.getsize(local_path)
            )
            print(self.color + "已获取云端上传链接，正在上传文档")
            log("已获取云端上传链接，正在上传文档", "info", logfile_only=True)
            self._cloud_put_cos(
                local_path,
                pre_import.get("COSPutURL"),
                pre_import.get("CustomHeader"),
            )
            print(self.color + "文档已上传，正在导入腾讯文档")
            log("文档已上传，正在导入腾讯文档", "info", logfile_only=True)
            progress_query_id = self._cloud_async_import(
                file_md5, file_name, pre_import.get("COSFileKey"), year_id
            )
            if not progress_query_id:
                raise Exception("未获取到导入进度查询凭证")
            file_info = self._cloud_import_progress(progress_query_id)
        except Exception as e:
            print(f"{self.color}上传{document}失败: {e}")
            log(f"上传{document}失败: {e}", "error", logfile_only=True)
            return False
        new_id = file_info.get("ID")
        print(f"{self.color}已将{document}上传到云端（文档ID: {new_id}）")
        log(
            f"已将{document}上传到云端（文档ID: {new_id}）",
            "info",
            logfile_only=True,
        )
        return True

    def do_upload(self, args: str):
        """
        上传本地文档到《朝花夕拾协议》云端。

        语法：upload <document> [<document> ...] [/?]
            document    指定的文档，可一次指定多个，用空格分隔。
                        若格式为<year>/<month>，则上传该月的事件记录文档，如“2026/10”表示2026年10月的事件记录文档。
                        若格式为<year>/annual_summary，则上传该年度总结，如2026/annual_summary表示2026年的年度总结。
            /?          显示此帮助文档。
        """
        tokens = args.split()
        if not tokens or tokens[0] == "/?":
            print(self.color + self.do_upload.__doc__)
            return
        years = self.YEARS
        documents = []
        invalid = False
        seen = set()
        for document in tokens:
            parts = document.split("/")
            if len(parts) != 2:
                print(f"{self.color}无效的文档格式: {document}")
                log(
                    f"无效的文档格式: {document}", "warning", logfile_only=True
                )
                invalid = True
                continue
            year, part = parts
            if year not in years:
                print(f"{self.color}无效的年份: {year}")
                log(f"无效的年份: {year}", "warning", logfile_only=True)
                invalid = True
                continue
            if part == "annual_summary":
                title = "年度总结"
            elif part.isdigit() and 1 <= int(part) <= 12:
                title = f"{part}月"
            else:
                print(f"{self.color}无效的文档格式: {document}")
                log(
                    f"无效的文档格式: {document}", "warning", logfile_only=True
                )
                invalid = True
                continue
            key = (year, title)
            if key in seen:
                continue
            seen.add(key)
            local_path = os.path.join(ftfpath, year, f"{title}.docx")
            if not os.path.exists(local_path):
                print(f"{self.color}未找到{document}的本地文档")
                log(
                    f"未找到{document}的本地文档", "warning", logfile_only=True
                )
                invalid = True
                continue
            documents.append(
                {
                    "document": document,
                    "year": year,
                    "title": title,
                    "local_path": local_path,
                }
            )
        if invalid or not documents:
            return
        if self._warn_access_token():
            return
        root_title = os.path.basename(ftfpath)
        year_ids = {}
        existing = {}
        try:
            root_id = self._cloud_find_folder(None, root_title)
            if root_id is None:
                print(
                    f"{self.color}未在腾讯文档云端找到《朝花夕拾协议》根目录“{root_title}”"
                )
                log(
                    f"未在腾讯文档云端找到《朝花夕拾协议》根目录“{root_title}”",
                    "warning",
                    logfile_only=True,
                )
                return
            for year in natsorted({doc["year"] for doc in documents}):
                year_id = self._cloud_find_folder(root_id, year)
                if year_id is None:
                    year_id = self._cloud_create_folder(year, root_id)
                    if not year_id:
                        raise Exception(f"创建{year}年文件夹失败")
                    print(f"{self.color}云端不存在{year}年文件夹，已创建")
                    log(
                        f"云端不存在{year}年文件夹，已创建",
                        "info",
                        logfile_only=True,
                    )
                year_ids[year] = year_id
                existing[year] = self._cloud_list_folder(year_id)
        except Exception as e:
            print(f"{self.color}访问腾讯文档云端失败: {e}")
            log(f"访问腾讯文档云端失败: {e}", "error", logfile_only=True)
            return
        conflicts = []
        for doc in documents:
            for item in existing.get(doc["year"], []):
                if (
                    item.get("type") != "folder"
                    and item.get("title") == doc["title"]
                ):
                    conflicts.append((doc, item))
        failed = set()
        if conflicts:
            print(f"{self.color}云端已存在以下同名文件：")
            log("云端已存在以下同名文件", "warning", logfile_only=True)
            for doc, item in conflicts:
                line = f"- {doc['document']}（文档ID: {item.get('ID')}）"
                print(f"{self.color}{line}")
                log(line, "info", logfile_only=True)
            if choice("YN", "是否先删除以上同名文件再上传") != 1:
                print(self.color + "已取消上传")
                log("已取消上传", "info", logfile_only=True)
                return
            for doc, item in conflicts:
                try:
                    self._cloud_delete_file(item.get("ID"))
                    print(f"{self.color}已删除云端同名文件 {item.get('ID')}")
                    log(
                        f"已删除云端同名文件 {item.get('ID')}",
                        "info",
                        logfile_only=True,
                    )
                except Exception as e:
                    print(f"{self.color}删除云端同名文件失败: {e}")
                    log(
                        f"删除云端同名文件失败: {e}",
                        "error",
                        logfile_only=True,
                    )
                    failed.add((doc["year"], doc["title"]))
        success_count = 0
        failure_count = 0
        for doc in documents:
            key = (doc["year"], doc["title"])
            if key in failed:
                failure_count += 1
                continue
            if self._upload_local_document(
                doc["document"],
                doc["local_path"],
                year_ids[doc["year"]],
            ):
                success_count += 1
            else:
                failure_count += 1
        if len(documents) > 1:
            message = (
                f"共处理{len(documents)}个文档，"
                f"成功{success_count}个，失败{failure_count}个"
            )
            print(f"{self.color}{message}")
            log(message, "info", logfile_only=True)

    def complete_upload(
        self, text: str, line: str, begidx: int, endidx: int
    ) -> list[str]:
        parts = text.split("/")
        year_part = parts[0] if len(parts) > 0 else ""
        month_part = parts[1] if len(parts) > 1 else ""
        if "/" not in text:
            return [f"{i}/" for i in self.YEARS if i.startswith(year_part)]
        if month_part == "":
            return [
                f"{year_part}/{i}" for i in [str(i) for i in range(1, 13)]
            ] + [f"{year_part}/annual_summary"]
        if month_part.startswith("a"):
            return (
                [f"{year_part}/annual_summary"]
                if "annual_summary".startswith(month_part)
                else []
            )
        return [
            f"{year_part}/{i}"
            for i in [str(i) for i in range(1, 13)]
            if i.startswith(month_part)
        ]


def help_ftf_admin():
    print(Fore.LIGHTRED_EX + "您已处在协议创始人权限下")
