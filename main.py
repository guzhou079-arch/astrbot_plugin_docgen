"""
AstrBot 文档工具箱插件 v1.1
==========================
生成功能：
  /文档 <描述>   → 生成 Word (.docx)
  /表格 <描述>   → 生成 Excel (.xlsx)
  /PPT <描述>    → 生成 PowerPoint (.pptx)

识别功能：
  /读文件           → 识别并分析最近发送的文件（PDF/Excel/CSV/Word）
  /读文件 总结一下   → 识别文件并按指令分析
  直接发送文件给 Bot → 自动缓存，后续用 /读文件 分析

支持平台：QQ / 微信 / 任何 AstrBot 已接入的平台
"""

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
#  常量 & 提示词
# ==========================================================================

MAX_EXTRACT_CHARS = 8000          # 提取文本发送给 LLM 的最大字符数
FILE_BUFFER_EXPIRE_MIN = 10       # 文件缓存过期时间（分钟）

PROMPT_DOCX = """你是文档内容生成助手。根据用户需求生成 Word 文档内容。
用户需求：{desc}
严格按以下 JSON 输出，不要有任何其他文字：
```json
{{"title":"文档标题","sections":[{{"heading":"章节标题","paragraphs":["段落1","段落2"]}}]}}
```
要求：内容详实，每段2-3句，至少3个章节。"""

PROMPT_XLSX = """你是表格内容生成助手。根据用户需求生成 Excel 表格内容。
用户需求：{desc}
严格按以下 JSON 输出，不要有任何其他文字：
```json
{{"title":"表格标题","sheet_name":"Sheet1","headers":["列1","列2"],"rows":[["a","b"]]}}
```
要求：数据合理，至少5行，列数按需调整。"""

PROMPT_PPTX = """你是PPT内容生成助手。根据用户需求生成演示文稿内容。
用户需求：{desc}
严格按以下 JSON 输出，不要有任何其他文字：
```json
{{"title":"标题","subtitle":"副标题","slides":[{{"title":"页标题","bullets":["要点1","要点2"]}}]}}
```
要求：至少5页，每页3-5个要点，精炼。"""

PROMPT_ANALYZE = """请分析以下从文件中提取的内容。{instruction}

文件名：{filename}
文件类型：{filetype}

--- 提取内容 ---
{content}
--- 内容结束 ---

请给出清晰的分析和总结。"""


# ==========================================================================
#  插件主体
# ==========================================================================

@register("astrbot_plugin_docgen", "Guzhou", "文档工具箱：生成与识别", "1.1.0")
class DocGenPlugin(Star):

    def __init__(self, context: Context):
        super().__init__(context)
        self.data_dir = self._init_data_dir()

    # ==================================================================
    #  基础工具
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
    #  LLM 调用（兼容多版本 AstrBot）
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
            f"LLM 调用失败，Provider={type(provider).__name__}, LLM={type(llm).__name__}。"
            "请在 main.py 的 _call_llm 方法中适配你的 AstrBot 版本。"
        )

    # ==================================================================
    #  文件发送（兼容不同平台）
    # ==================================================================

    def _make_file_result(self, event, filepath: str, label: str):
        fname = os.path.basename(filepath)
        try:
            from astrbot.api.message_components import File as FileComp
            return event.chain_result([
                Plain(f"✅ {label}：{fname}\n"),
                FileComp(file=filepath, name=fname),
            ])
        except Exception:
            pass
        return event.plain_result(f"✅ {label}：{fname}\n📁 路径：{filepath}")

    # ==================================================================
    #  文件生成 - Word / Excel / PPT
    # ==================================================================

    def _build_docx(self, data: dict) -> str:
        doc = DocxDocument()
        style = doc.styles["Normal"]
        style.font.name = "微软雅黑"
        style.font.size = Pt(11)

        h = doc.add_heading(data.get("title", "文档"), level=0)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER

        for sec in data.get("sections", []):
            doc.add_heading(sec.get("heading", ""), level=1)
            for p in sec.get("paragraphs", []):
                doc.add_paragraph(str(p))

        path = self._gen_path("docx")
        doc.save(path)
        return path

    def _build_xlsx(self, data: dict) -> str:
        wb = Workbook()
        ws = wb.active
        ws.title = data.get("sheet_name", "Sheet1")

        hdr_font = Font(name="微软雅黑", bold=True, size=11, color="FFFFFF")
        hdr_fill = PatternFill("solid", fgColor="4472C4")
        hdr_align = Alignment(horizontal="center", vertical="center")
        border = Border(left=Side("thin"), right=Side("thin"),
                        top=Side("thin"), bottom=Side("thin"))
        body_font = Font(name="微软雅黑", size=10)

        for ci, h in enumerate(data.get("headers", []), 1):
            c = ws.cell(row=1, column=ci, value=h)
            c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, hdr_align, border

        for ri, row in enumerate(data.get("rows", []), 2):
            for ci, val in enumerate(row, 1):
                try:
                    val = float(val) if "." in str(val) else int(val)
                except (ValueError, TypeError):
                    pass
                c = ws.cell(row=ri, column=ci, value=val)
                c.font, c.border = body_font, border
                c.alignment = Alignment(vertical="center")

        for col_cells in ws.columns:
            letter = col_cells[0].column_letter
            width = max(len(str(c.value or "")) for c in col_cells) * 2.2 + 3
            ws.column_dimensions[letter].width = min(width, 60)

        path = self._gen_path("xlsx")
        wb.save(path)
        return path

    def _build_pptx(self, data: dict) -> str:
        prs = Presentation()
        prs.slide_width = PptxInches(13.333)
        prs.slide_height = PptxInches(7.5)

        sl = prs.slides.add_slide(prs.slide_layouts[0])
        sl.shapes.title.text = data.get("title", "演示文稿")
        try:
            sl.placeholders[1].text = data.get("subtitle", "")
        except (KeyError, IndexError):
            pass

        for sd in data.get("slides", []):
            sl = prs.slides.add_slide(prs.slide_layouts[1])
            sl.shapes.title.text = sd.get("title", "")
            try:
                tf = sl.placeholders[1].text_frame
                tf.clear()
                for i, b in enumerate(sd.get("bullets", [])):
                    if i == 0:
                        tf.paragraphs[0].text = str(b)
                    else:
                        p = tf.add_paragraph()
                        p.text = str(b)
                        p.level = 0
            except (KeyError, IndexError):
                pass

        path = self._gen_path("pptx")
        prs.save(path)
        return path

    # ==================================================================
    #  文件读取 - PDF / Excel / CSV / Word
    # ==================================================================

    def _read_pdf(self, filepath: str) -> str:
        """提取 PDF 文本"""
        texts = []
        with pdfplumber.open(filepath) as pdf:
            for i, page in enumerate(pdf.pages):
                t = page.extract_text()
                if t:
                    texts.append(f"[第{i+1}页]\n{t}")
                # 提取表格
                tables = page.extract_tables()
                for ti, table in enumerate(tables):
                    if table:
                        rows_str = "\n".join(
                            " | ".join(str(cell or "") for cell in row)
                            for row in table
                        )
                        texts.append(f"[第{i+1}页-表格{ti+1}]\n{rows_str}")

                if len("\n".join(texts)) > MAX_EXTRACT_CHARS:
                    texts.append(f"\n…（共{len(pdf.pages)}页，已截取前{i+1}页）")
                    break
        return "\n\n".join(texts) if texts else "（未提取到文本内容，可能是扫描件/图片PDF）"

    def _read_excel(self, filepath: str) -> str:
        """提取 Excel 内容"""
        wb = load_workbook(filepath, read_only=True, data_only=True)
        texts = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            texts.append(f"【工作表：{sheet_name}】")
            row_count = 0
            for row in ws.iter_rows(values_only=True):
                line = " | ".join(str(cell if cell is not None else "") for cell in row)
                texts.append(line)
                row_count += 1
                if len("\n".join(texts)) > MAX_EXTRACT_CHARS:
                    texts.append(f"…（已截取前{row_count}行）")
                    break
        wb.close()
        return "\n".join(texts) if texts else "（表格为空）"

    def _read_csv(self, filepath: str) -> str:
        """提取 CSV 内容"""
        texts = []
        # 尝试多种编码
        for enc in ("utf-8", "gbk", "gb2312", "utf-8-sig"):
            try:
                with open(filepath, "r", encoding=enc) as f:
                    reader = csv.reader(f)
                    for i, row in enumerate(reader):
                        texts.append(" | ".join(row))
                        if len("\n".join(texts)) > MAX_EXTRACT_CHARS:
                            texts.append(f"…（已截取前{i+1}行）")
                            break
                break
            except (UnicodeDecodeError, UnicodeError):
                texts.clear()
                continue
        return "\n".join(texts) if texts else "（无法解析CSV，编码不支持）"

    def _read_docx(self, filepath: str) -> str:
        """提取 Word 文档文本"""
        doc = DocxDocument(filepath)
        texts = []
        for para in doc.paragraphs:
            if para.text.strip():
                texts.append(para.text)
            if len("\n".join(texts)) > MAX_EXTRACT_CHARS:
                texts.append("…（内容过长，已截取）")
                break

        # 也提取表格
        for ti, table in enumerate(doc.tables):
            texts.append(f"\n[表格{ti+1}]")
            for row in table.rows:
                cells = " | ".join(cell.text.strip() for cell in row.cells)
                texts.append(cells)
            if len("\n".join(texts)) > MAX_EXTRACT_CHARS:
                break

        return "\n".join(texts) if texts else "（文档为空）"

    def _read_file_by_ext(self, filepath: str, ext: str) -> tuple[str, str]:
        """
        根据扩展名选择读取方式。
        返回 (提取的文本, 文件类型描述)
        """
        ext = ext.lower()
        if ext == ".pdf":
            return self._read_pdf(filepath), "PDF 文档"
        elif ext in (".xlsx", ".xls"):
            return self._read_excel(filepath), "Excel 表格"
        elif ext == ".csv":
            return self._read_csv(filepath), "CSV 文件"
        elif ext in (".docx", ".doc"):
            return self._read_docx(filepath), "Word 文档"
        else:
            raise ValueError(f"暂不支持 {ext} 格式。目前支持：PDF / Excel / CSV / Word")

    # ==================================================================
    #  文件下载
    # ==================================================================

    async def _download_file(self, url: str, filename: str = "") -> str:
        """下载文件到本地临时目录，返回本地路径"""
        # 如果是本地路径，直接返回
        if os.path.isfile(url):
            return url
        if url.startswith("file://"):
            local = url[7:]
            if os.path.isfile(local):
                return local

        # 从 URL 推断扩展名
        ext = ""
        if filename:
            _, ext = os.path.splitext(filename)
        if not ext:
            # 从 URL 路径推断
            path_part = url.split("?")[0]
            _, ext = os.path.splitext(path_part)
        if not ext:
            ext = ".bin"

        local_path = os.path.join(self.data_dir,
                                  f"recv_{uuid.uuid4().hex[:8]}{ext}")

        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(url, timeout=aiohttp.ClientTimeout(total=60)) as resp:
                    if resp.status != 200:
                        raise RuntimeError(f"下载失败，HTTP {resp.status}")
                    # 尝试从 Content-Disposition 获取文件名
                    if not filename:
                        cd = resp.headers.get("Content-Disposition", "")
                        m = re.search(r'filename="?([^";\n]+)"?', cd)
                        if m:
                            filename = m.group(1)
                            _, new_ext = os.path.splitext(filename)
                            if new_ext:
                                local_path = os.path.join(
                                    self.data_dir,
                                    f"recv_{uuid.uuid4().hex[:8]}{new_ext}"
                                )
                    with open(local_path, "wb") as f:
                        async for chunk in resp.content.iter_chunked(8192):
                            f.write(chunk)
        except aiohttp.ClientError as e:
            raise RuntimeError(f"文件下载失败：{e}")

        return local_path

    # ==================================================================
    #  从消息事件中查找文件
    # ==================================================================

    def _get_unified_id(self, event: AstrMessageEvent) -> str:
        """获取会话唯一标识（群号或私聊ID）"""
        try:
            return str(event.unified_msg_origin or event.session_id or "default")
        except Exception:
            return "default"

    def _find_file_in_event(self, event: AstrMessageEvent) -> tuple[str, str] | None:
        """
        从消息事件中查找文件。
        返回 (file_url_or_path, filename) 或 None。
        尝试顺序：
          1. 当前消息中的文件组件
          2. 缓存的最近文件
        """
        # 1. 当前消息链中查找文件
        try:
            components = []
            # 不同版本的 AstrBot 获取消息链方式不同
            if hasattr(event, "message_obj") and event.message_obj:
                msg = event.message_obj
                if hasattr(msg, "message") and isinstance(msg.message, list):
                    components = msg.message
                elif hasattr(msg, "message_chain") and isinstance(msg.message_chain, list):
                    components = msg.message_chain
            if hasattr(event, "get_messages"):
                components = event.get_messages() or components

            for comp in components:
                comp_type = getattr(comp, "type", "")
                if comp_type in ("file", "File"):
                    url = getattr(comp, "file", None) or getattr(comp, "url", None)
                    name = getattr(comp, "name", "") or getattr(comp, "filename", "")
                    if url:
                        return (url, name)
        except Exception:
            pass

        # 2. 未找到
        return None

    # ==================================================================
    #  命令：生成文档
    # ==================================================================

    @filter.command("文档")
    async def cmd_docx(self, event: AstrMessageEvent):
        """生成 Word 文档"""
        desc = event.message_str.strip()
        if not desc:
            yield event.plain_result("用法：/文档 <描述>\n例：/文档 写一份关于AI发展趋势的报告")
            return
        yield event.plain_result("📝 正在生成 Word 文档…")
        try:
            raw = await self._call_llm(PROMPT_DOCX.format(desc=desc))
            data = self._parse_json(raw)
            path = self._build_docx(data)
            yield self._make_file_result(event, path, "Word 文档")
        except Exception as e:
            self.context.logger.error(f"[docgen] DOCX: {traceback.format_exc()}")
            yield event.plain_result(f"❌ 文档生成失败：{e}")

    @filter.command("表格")
    async def cmd_xlsx(self, event: AstrMessageEvent):
        """生成 Excel 表格"""
        desc = event.message_str.strip()
        if not desc:
            yield event.plain_result("用法：/表格 <描述>\n例：/表格 一份季度销售数据统计表")
            return
        yield event.plain_result("📊 正在生成 Excel 表格…")
        try:
            raw = await self._call_llm(PROMPT_XLSX.format(desc=desc))
            data = self._parse_json(raw)
            path = self._build_xlsx(data)
            yield self._make_file_result(event, path, "Excel 表格")
        except Exception as e:
            self.context.logger.error(f"[docgen] XLSX: {traceback.format_exc()}")
            yield event.plain_result(f"❌ 表格生成失败：{e}")

    @filter.command("PPT")
    async def cmd_pptx(self, event: AstrMessageEvent):
        """生成 PPT"""
        desc = event.message_str.strip()
        if not desc:
            yield event.plain_result("用法：/PPT <描述>\n例：/PPT 人工智能在教育领域的应用")
            return
        yield event.plain_result("📊 正在生成 PPT…")
        try:
            raw = await self._call_llm(PROMPT_PPTX.format(desc=desc))
            data = self._parse_json(raw)
            path = self._build_pptx(data)
            yield self._make_file_result(event, path, "PPT")
        except Exception as e:
            self.context.logger.error(f"[docgen] PPTX: {traceback.format_exc()}")
            yield event.plain_result(f"❌ PPT生成失败：{e}")

    # ==================================================================
    #  命令：读取/分析文件
    # ==================================================================

    @filter.command("读文件")
    async def cmd_read(self, event: AstrMessageEvent):
        """
        读取并分析文件。
        用法：
          1. 先发送文件，再发 /读文件
          2. /读文件 帮我总结一下    （带分析指令）
        支持格式：PDF / Excel / CSV / Word
        """
        instruction = event.message_str.strip()

        # 查找文件
        result = self._find_file_in_event(event)
        if result is None:
            yield event.plain_result(
                "📎 未找到文件。请在发送文件时附带 /读文件 命令，\n"
                "或回复一条包含文件的消息并输入 /读文件\n"
                "支持格式：PDF / Excel (.xlsx) / CSV / Word (.docx)"
            )
            return

        file_url, filename = result
        yield event.plain_result(f"📖 正在读取文件 {filename or '(未知)'}…")

        try:
            # 下载文件
            local_path = await self._download_file(file_url, filename)

            # 获取扩展名
            ext = ""
            if filename:
                _, ext = os.path.splitext(filename)
            if not ext:
                _, ext = os.path.splitext(local_path)

            if not ext:
                yield event.plain_result("❌ 无法识别文件类型，请确保文件有正确的扩展名。")
                return

            # 提取内容
            content, filetype = self._read_file_by_ext(local_path, ext)

            if not content.strip():
                yield event.plain_result(f"⚠️ 从 {filetype} 中未提取到文本内容。")
                return

            # 如果内容很短，直接返回
            if len(content) < 200 and not instruction:
                yield event.plain_result(f"📄 {filetype}内容：\n\n{content}")
                return

            # 调用 LLM 分析
            prompt = PROMPT_ANALYZE.format(
                instruction=instruction or "请总结文件的主要内容。",
                filename=filename or "未知",
                filetype=filetype,
                content=content[:MAX_EXTRACT_CHARS],
            )

            analysis = await self._call_llm(prompt)
            
            # 构建回复
            header = f"📄 {filetype}分析结果"
            if filename:
                header += f"（{filename}）"
            
            yield event.plain_result(f"{header}\n\n{analysis}")

        except Exception as e:
            self.context.logger.error(f"[docgen] 读文件: {traceback.format_exc()}")
            yield event.plain_result(f"❌ 文件读取失败：{e}")

    @filter.command("文件帮助")
    async def cmd_help(self, event: AstrMessageEvent):
        """显示文档工具箱帮助"""
        yield event.plain_result(
            "📦 文档工具箱 v1.1\n"
            "━━━━━━━━━━━━━━━━\n"
            "📝 生成文档：\n"
            "  /文档 <描述>\n"
            "  /表格 <描述>\n"
            "  /PPT <描述>\n"
            "\n"
            "📖 识别文件：\n"
            "  发送文件时附带 /读文件\n"
            "  或回复文件消息输入 /读文件\n"
            "\n"
            "支持格式：PDF / Excel / CSV / Word"
        )
