""" AstrBot 文档工具箱插件 v1.1 ========================== 生成功能： /文档 <描述> → 生成 Word (.docx) /表格 <描述> → 生成 Excel (.xlsx) /PPT <描述> → 生成 PowerPoint (.pptx) 识别功能： /读文件 → 识别并分析最近发送的文件（PDF/Excel/CSV/Word） /读文件 总结一下 → 识别文件并按指令分析 直接发送文件给 Bot → 自动缓存，后续用 /读文件 分析 支持平台：QQ / 微信 / 任何 AstrBot 已接入的平台 """

import csv
import io
import json
import os
import re
import tempfile
import traceback
import uuid
from collections import defaultdict
from datetime import datetime

import aiohttp

from astrbot.api.star import Context, Star, register
from astrbot.api.event import filter, AstrMessageEvent
from astrbot.api.message_components import Plain

# ---- 生成库 ----
from docx import Document as DocxDocument
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

from pptx import Presentation
from pptx.util import Inches as PptxInches

# ---- 读取库 ----
import pdfplumber


# ==========================================================================
# 常量 & 提示词
# ==========================================================================

MAX_EXTRACT_CHARS = 8000          # 提取文本发送给 LLM 的最大字符数
FILE_BUFFER_EXPIRE_MIN = 10       # 文件缓存过期时间（分钟）

PROMPT_DOCX = """你是文档内容生成助手。根据用户需求生成 Word 文档内容。 用户需求：{desc} 严格按以下 JSON 输出，不要有任何其他文字： ```json {{"title":"文档标题","sections":[{{"heading":"章节标题","paragraphs":["段落1","段落2"]}}]}} ``` 要求：内容详实，每段2-3句，至少3个章节。"""

PROMPT_XLSX = """你是表格内容生成助手。根据用户需求生成 Excel 表格内容。 用户需求：{desc} 严格按以下 JSON 输出，不要有任何其他文字： ```json {{"title":"表格标题","sheet_name":"Sheet1","headers":["列1","列2"],"rows":[["a","b"]]}} ``` 要求：数据合理，至少5行，列数按需调整。"""

PROMPT_PPTX = """你是PPT内容生成助手。根据用户需求生成演示文稿内容。 用户需求：{desc} 严格按以下 JSON 输出，不要有任何其他文字： ```json {{"title":"标题","subtitle":"副标题","slides":[{{"title":"页标题","bullets":["要点1","要点2"]}}]}} ``` 要求：至少5页，每页3-5个要点，精炼。"""

PROMPT_ANALYZE = """请分析以下从文件中提取的内容。{instruction} 文件名：{filename} 文件类型：{filetype} --- 提取内容 --- {content} --- 内容结束 --- 请给出清晰的分析和总结。"""


# ==========================================================================
# 插件主体
# ==========================================================================

@register("astrbot_plugin_docgen", "Guzhou", "文档工具箱：生成与识别", "1.1.0")
class DocGenPlugin(Star):

    def __init__(self, context: Context):
        super().__init__(context)
        self.data_dir = self._init_data_dir()

    # ==================================================================
    # 基础工具
    # ==================================================================

    def _init_data_dir(self) -> str:
        try:
            d = os.path.join(self.context.get_base_dir(), "data",
                             "plugin_data", "astrbot_plugin_docgen")
        except Exception:
            d = os.path.join(os.path.dirname(__file__), "generated")
        os.makedirs(d, exist_ok=True)
        return d

    def _gen_path(self, ext: str) -> str:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        return os.path.join(self.data_dir, f"doc_{ts}_{uuid.uuid4().hex[:4]}.{ext}")

@staticmethod
    def _parse_json(text: str) -> dict:
        m = re.search(r"```(?:json)?\s*\n?(.*?)\n?\s*```", text, re.DOTALL)
        if m:
            return json.loads(m.group(1).strip())
        m = re.search(r"\{[\s\S]*\}", text)
        if m:
            return json.loads(m.group(0))
        raise ValueError("LLM 响应中未找到有效 JSON，请重试。")

@staticmethod
    def _extract_llm_text(resp) -> str:
        for attr in ("completion_text", "text", "content", "message"):
            val = getattr(resp, attr, None)
            if val and isinstance(val, str):
                return val
        if isinstance(resp, str):
            return resp
        return str(resp)

    # ==================================================================
    # LLM 调用（兼容多版本 AstrBot）
    # ==================================================================

    async def _call_llm(self, prompt: str) -> str:
        provider = self.context.get_using_provider()
        if provider is None:
            raise RuntimeError("没有可用的 LLM 提供商，请在 AstrBot 后台配置。")

        llm = getattr(provider, "llm_instance", None) or provider
        sid = f"docgen_{uuid.uuid4().hex[:8]}"

        # 方式 1: text_chat(prompt, session_id=...)
        if hasattr(llm, "text_chat"):
            try:
                resp = await llm.text_chat(prompt, session_id=sid)
                return self._extract_llm_text(resp)
            except TypeError:
                try:
                    resp = await llm.text_chat(prompt)
                    return self._extract_llm_text(resp)
                except Exception:
                    pass

        # 方式 2: chat_completion([messages])
        if hasattr(llm, "chat_completion"):
            try:
                resp = await llm.chat_completion([{"role": "user", "content": prompt}])
                return self._extract_llm_text(resp)
            except Exception:
                pass

        raise RuntimeError(
          