"""
Word文档生成器
从MinerU解析结果生成可编辑的Word文档
"""

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from PIL import Image
from loguru import logger
import os
from typing import List, Dict, Any, Optional
from pathlib import Path
from models import MinerUResult, ContentBlock


class WordGenerator:
    """Word文档生成器"""

    def __init__(self, output_dir: str = "output"):
        """
        初始化生成器

        Args:
            output_dir: 输出目录
        """
        self.output_dir = output_dir
        os.makedirs(output_dir, exist_ok=True)
        logger.add(os.path.join(output_dir, "word_generation.log"))

    def create_document(self, title: str = "MinerU转换文档") -> Document:
        """
        创建新文档

        Args:
            title: 文档标题

        Returns:
            Document对象
        """
        doc = Document()

        # 设置默认样式
        self._setup_styles(doc)

        # 添加标题
        title_para = doc.add_heading(title, level=0)
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # 添加元信息
        doc.add_paragraph("由MineRU结果转换器生成")
        doc.add_paragraph("")

        return doc

    def _setup_styles(self, doc: Document):
        """设置文档样式"""
        # 设置默认字体
        doc.styles['Normal'].font.name = '宋体'
        doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        doc.styles['Normal'].font.size = Pt(12)

        # 标题1样式
        heading1 = doc.styles['Heading 1']
        heading1.font.name = '黑体'
        heading1._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        heading1.font.size = Pt(16)
        heading1.font.bold = True

        # 标题2样式
        heading2 = doc.styles['Heading 2']
        heading2.font.name = '黑体'
        heading2._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        heading2.font.size = Pt(14)
        heading2.font.bold = True

        # 标题3样式
        heading3 = doc.styles['Heading 3']
        heading3.font.name = '黑体'
        heading3._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        heading3.font.size = Pt(13)
        heading3.font.bold = True

    def _add_heading_with_level(self, doc: Document, text: str, level: int):
        """
        添加带级别的标题

        Args:
            doc: Document对象
            text: 标题文本
            level: 标题级别 (1-9)
        """
        if level > 9:
            level = 9

        # 根据layout类型调整样式
        if level == 1:
            heading = doc.add_heading(text, level=0)
            heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            heading = doc.add_heading(text, level=min(level - 1, 8))

    def _add_paragraph(self, doc: Document, text: str, style: str = None):
        """
        添加段落

        Args:
            doc: Document对象
            text: 段落文本
            style: 样式名称
        """
        para = doc.add_paragraph(text, style=style)
        para.paragraph_format.line_spacing = 1.5
        para.paragraph_format.first_line_indent = Pt(24)  # 首行缩进

    def _add_table_from_html(self, doc: Document, html: str):
        """
        从HTML添加表格

        Args:
            doc: Document对象
            html: HTML表格字符串
        """
        try:
            # 解析HTML表格
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html, 'html.parser')
            table_tag = soup.find('table')

            if not table_tag:
                return

            # 获取行
            rows = table_tag.find_all('tr')
            if not rows:
                return

            # 获取列数
            max_cols = 0
            cell_data = []
            for row in rows:
                cells = row.find_all(['td', 'th'])
                row_data = [cell.get_text(strip=True) for cell in cells]
                max_cols = max(max_cols, len(row_data))
                cell_data.append(row_data)

            if max_cols == 0:
                return

            # 创建Word表格
            table = doc.add_table(rows=len(cell_data), cols=max_cols)
            table.style = 'Table Grid'

            for i, row_data in enumerate(cell_data):
                for j, cell_text in enumerate(row_data):
                    cell = table.rows[i].cells[j]
                    cell.text = cell_text

        except Exception as e:
            logger.warning(f"解析HTML表格失败: {e}")
            # 添加纯文本版本
            self._add_paragraph(doc, "[表格内容]")

    def _add_image(self, doc: Document, image_path: str, width: float = 6.0):
        """
        添加图片

        Args:
            doc: Document对象
            image_path: 图片路径
            width: 宽度（英寸）
        """
        if not os.path.exists(image_path):
            logger.warning(f"图片文件不存在: {image_path}")
            return

        try:
            # 限制图片宽度
            doc.add_picture(image_path, width=Inches(width))
            logger.debug(f"添加图片: {image_path}")
        except Exception as e:
            logger.warning(f"添加图片失败: {e}")

    def generate_from_result(self, result: MinerUResult,
                             output_filename: str = "output.docx",
                             title: str = None) -> str:
        """
        从解析结果生成Word文档

        Args:
            result: MinerUResult对象
            output_filename: 输出文件名
            title: 文档标题

        Returns:
            输出文件路径
        """
        logger.info("开始生成Word文档")

        doc = self.create_document(title or "MinerU转换文档")

        # 获取结构化数据
        structure = result.get_structure_text()

        for page_data in structure:
            page_num = page_data["page"]

            # 如果有多页，添加分页符
            if page_num > 1:
                doc.add_page_break()

            # 添加页面标题
            doc.add_heading(f"第 {page_num} 页", level=1)

            # 处理每个元素
            for item in page_data["items"]:
                item_type = item["type"]
                content = item.get("content", "")
                layout = item.get("layout", "")

                if item_type == "text":
                    if layout == "title":
                        self._add_heading_with_level(doc, content, 2)
                    else:
                        self._add_paragraph(doc, content)

                elif item_type == "table":
                    # 添加表格
                    if "html" in item:
                        self._add_table_from_html(doc, item["html"])
                    else:
                        self._add_paragraph(doc, content or "[表格]")

                elif item_type == "image":
                    # 添加图片
                    image_path = item.get("image_path", "")
                    if image_path:
                        self._add_image(doc, image_path)
                    # 添加图片说明
                    if content:
                        self._add_paragraph(doc, f"图: {content}")

                elif item_type == "equation":
                    # 公式通常显示为LaTeX或HTML
                    if "html" in item:
                        self._add_paragraph(doc, f"[公式]: {item['html']}")
                    else:
                        self._add_paragraph(doc, content or "[公式]")

        # 保存文档
        output_path = os.path.join(self.output_dir, output_filename)
        doc.save(output_path)
        logger.info(f"Word文档已保存: {output_path}")

        return output_path

    def generate_from_file(self, json_path: str,
                           output_filename: str = None,
                           title: str = None) -> str:
        """
        从JSON文件生成Word文档

        Args:
            json_path: JSON文件路径
            output_filename: 输出文件名
            title: 文档标题

        Returns:
            输出文件路径
        """
        # 加载解析结果
        result = MinerUResult.load_from_json(json_path)

        # 生成输出文件名
        if output_filename is None:
            output_filename = os.path.splitext(os.path.basename(json_path))[0] + ".docx"

        return self.generate_from_result(result, output_filename, title)

    def generate_simple_text(self, result: MinerUResult,
                             output_filename: str = "output.docx",
                             title: str = "MinerU转换文档") -> str:
        """
        生成纯文本格式的Word文档（简化版）

        Args:
            result: MinerUResult对象
            output_filename: 输出文件名
            title: 文档标题

        Returns:
            输出文件路径
        """
        logger.info("生成简化版Word文档")

        doc = self.create_document(title)
        all_text = result.get_all_text()

        # 按页面分割
        pages = all_text.split("\n\n")
        for i, page_text in enumerate(pages):
            if i > 0:
                doc.add_page_break()

            doc.add_heading(f"第 {i+1} 页", level=1)
            paragraphs = page_text.split("\n")

            for para in paragraphs:
                if para.strip():
                    self._add_paragraph(doc, para.strip())

        output_path = os.path.join(self.output_dir, output_filename)
        doc.save(output_path)
        logger.info(f"Word文档已保存: {output_path}")

        return output_path

    def generate_with_images(self, result: MinerUResult,
                             output_filename: str = "output.docx",
                             title: str = "MinerU转换文档",
                             image_dir: str = None) -> str:
        """
        生成包含图片的Word文档

        Args:
            result: MinerUResult对象
            output_filename: 输出文件名
            title: 文档标题
            image_dir: 图片目录

        Returns:
            输出文件路径
        """
        logger.info("生成包含图片的Word文档")

        doc = self.create_document(title)
        structure = result.get_structure_text()

        for page_data in structure:
            page_num = page_data["page"]

            if page_num > 1:
                doc.add_page_break()

            doc.add_heading(f"第 {page_num} 页", level=1)

            for item in page_data["items"]:
                item_type = item["type"]

                if item_type == "text":
                    content = item.get("content", "")
                    layout = item.get("layout", "")

                    if layout == "title":
                        self._add_heading_with_level(doc, content, 2)
                    else:
                        self._add_paragraph(doc, content)

                elif item_type == "table":
                    if "html" in item:
                        self._add_table_from_html(doc, item["html"])
                    doc.add_paragraph("")

                elif item_type == "image":
                    image_path = item.get("image_path", "")
                    if image_path:
                        # 尝试不同路径
                        possible_paths = [
                            image_path,
                            os.path.join(image_dir, os.path.basename(image_path)) if image_dir else None,
                            os.path.join(os.path.dirname(json_path), image_path) if 'json_path' in dir() else None
                        ]

                        for path in possible_paths:
                            if path and os.path.exists(path):
                                self._add_image(doc, path)
                                break

                    content = item.get("content", "")
                    if content:
                        self._add_paragraph(doc, f"图: {content}")

                elif item_type == "equation":
                    content = item.get("content", "")
                    if content:
                        self._add_paragraph(doc, f"[公式] {content}")

        output_path = os.path.join(self.output_dir, output_filename)
        doc.save(output_path)
        logger.info(f"Word文档已保存: {output_path}")

        return output_path
