"""
PPT生成器
从MinerU解析结果生成可编辑的PPT演示文稿
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image
from loguru import logger
import os
from typing import List, Dict, Any, Optional
from pathlib import Path
from models import MinerUResult, ContentBlock


class PPTGenerator:
    """PPT演示文稿生成器"""

    # 预设颜色方案
    COLOR_SCHEMES = {
        "default": {
            "background": RGBColor(255, 255, 255),
            "title": RGBColor(0, 0, 0),
            "body": RGBColor(50, 50, 50),
            "accent": RGBColor(0, 112, 192),
            "highlight": RGBColor(255, 200, 0)
        },
        "dark": {
            "background": RGBColor(30, 30, 30),
            "title": RGBColor(255, 255, 255),
            "body": RGBColor(200, 200, 200),
            "accent": RGBColor(0, 176, 80),
            "highlight": RGBColor(255, 200, 0)
        },
        "business": {
            "background": RGBColor(240, 240, 240),
            "title": RGBColor(0, 51, 102),
            "body": RGBColor(60, 60, 60),
            "accent": RGBColor(255, 102, 0),
            "highlight": RGBColor(255, 200, 0)
        },
        "blue": {
            "background": RGBColor(248, 250, 252),
            "title": RGBColor(15, 23, 42),
            "body": RGBColor(51, 65, 85),
            "accent": RGBColor(59, 130, 246),
            "highlight": RGBColor(251, 191, 36)
        }
    }

    def __init__(self, output_dir: str = "output",
                 color_scheme: str = "default"):
        """
        初始化生成器

        Args:
            output_dir: 输出目录
            color_scheme: 颜色方案
        """
        self.output_dir = output_dir
        self.color_scheme = self.COLOR_SCHEMES.get(color_scheme, self.COLOR_SCHEMES["default"])
        os.makedirs(output_dir, exist_ok=True)
        logger.add(os.path.join(output_dir, "ppt_generation.log"))

    def create_presentation(self, title: str = "MinerU转换演示文稿") -> Presentation:
        """
        创建新演示文稿

        Args:
            title: 标题

        Returns:
            Presentation对象
        """
        prs = Presentation()
        prs.slide_width = Inches(13.333)  # 16:9 宽屏
        prs.slide_height = Inches(7.5)

        # 创建标题页
        title_slide_layout = prs.slide_layouts[0]  # 标题幻灯片
        slide = prs.slides.add_slide(title_slide_layout)

        title_shape = slide.shapes.title
        subtitle_shape = slide.placeholders[1]

        title_shape.text = title
        subtitle_shape.text = "由MineRU结果转换器生成"

        return prs

    def add_title_slide(self, prs: Presentation, title: str, subtitle: str = ""):
        """
        添加标题页

        Args:
            prs: Presentation对象
            title: 标题
            subtitle: 副标题
        """
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        slide.shapes.title.text = title

        if subtitle:
            slide.placeholders[1].text = subtitle

    def add_content_slide(self, prs: Presentation, title: str,
                          content_lines: List[str],
                          layout: str = "title_content"):
        """
        添加内容幻灯片

        Args:
            prs: Presentation对象
            title: 标题
            content_lines: 内容行列表
            layout: 布局类型
        """
        if layout == "title_only":
            slide = prs.slides.add_slide(prs.slide_layouts[5])
            slide.shapes.title.text = title
            return slide

        slide = prs.slides.add_slide(prs.slide_layouts[1])  # 标题+内容
        slide.shapes.title.text = title

        # 添加内容
        body_shape = slide.placeholders[1]
        tf = body_shape.text_frame
        tf.clear()

        for i, line in enumerate(content_lines):
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()

            p.text = line
            p.font.size = Pt(18)
            p.level = 0
            p.space_after = Pt(8)

        return slide

    def add_image_slide(self, prs: Presentation, title: str,
                        image_path: str, caption: str = ""):
        """
        添加图片幻灯片

        Args:
            prs: Presentation对象
            title: 标题
            image_path: 图片路径
            caption: 图片说明
        """
        slide = prs.slides.add_slide(prs.slide_layouts[5])  # 空白布局

        # 添加标题
        title_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(0.3),
            Inches(12), Inches(0.8)
        )
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(32)
        p.font.bold = True

        # 添加图片
        if os.path.exists(image_path):
            try:
                # 计算图片尺寸
                with Image.open(image_path) as img:
                    img_width, img_height = img.size
                    aspect_ratio = img_height / img_width

                # 限制宽度
                max_width = Inches(10)
                max_height = Inches(5)

                if img_width > 0:
                    width = max_width
                    height = width * aspect_ratio

                    if height > max_height:
                        height = max_height
                        width = height / aspect_ratio

                left = (Inches(13.333) - width) / 2
                top = Inches(1.5)

                slide.shapes.add_picture(
                    image_path, left, top, width=width
                )
                logger.debug(f"添加图片: {image_path}")

            except Exception as e:
                logger.warning(f"添加图片失败: {e}")

        # 添加说明
        if caption:
            caption_box = slide.shapes.add_textbox(
                Inches(1), Inches(6.5),
                Inches(11), Inches(0.8)
            )
            tf = caption_box.text_frame
            p = tf.paragraphs[0]
            p.text = f"图: {caption}"
            p.font.size = Pt(14)
            p.alignment = PP_ALIGN.CENTER

        return slide

    def add_table_slide(self, prs: Presentation, title: str,
                        html_table: str):
        """
        添加表格幻灯片

        Args:
            prs: Presentation对象
            title: 标题
            html_table: HTML表格字符串
        """
        slide = prs.slides.add_slide(prs.slide_layouts[5])

        # 添加标题
        title_box = slide.shapes.add_textbox(
            Inches(0.5), Inches(0.3),
            Inches(12), Inches(0.8)
        )
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(32)
        p.font.bold = True

        # 解析HTML表格
        try:
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html_table, 'html.parser')
            table_tag = soup.find('table')

            if table_tag:
                rows = table_tag.find_all('tr')
                if rows:
                    max_cols = max(len(row.find_all(['td', 'th'])) for row in rows)

                    # 创建表格
                    table = slide.shapes.add_table(
                        len(rows), max_cols,
                        Inches(1), Inches(1.5),
                        Inches(11), Inches(4)
                    ).table

                    table.style = 'Table Grid'

                    for i, row in enumerate(rows):
                        cells =row.find_all(['td', 'th'])
                        for j, cell in enumerate(cells):
                            if j < max_cols:
                                table.rows[i].cells[j].text = cell.get_text(strip=True)

        except Exception as e:
            logger.warning(f"解析HTML表格失败: {e}")
            # 添加文本说明
            text_box = slide.shapes.add_textbox(
                Inches(1), Inches(2),
                Inches(11), Inches(3)
            )
            text_box.text_frame.text = "[表格内容无法显示，请查看源文件]"

        return slide

    def generate_from_result(self, result: MinerUResult,
                             output_filename: str = "output.pptx",
                             title: str = None,
                             slides_per_page: int = 1) -> str:
        """
        从解析结果生成PPT

        Args:
            result: MinerUResult对象
            output_filename: 输出文件名
            title: 演示文稿标题
            slides_per_page: 每页PDF生成的幻灯片数量

        Returns:
            输出文件路径
        """
        logger.info("开始生成PPT演示文稿")

        prs = self.create_presentation(title or "MinerU转换演示文稿")

        structure = result.get_structure_text()

        slide_count = 0

        for page_data in structure:
            page_num = page_data["page"]
            items = page_data["items"]

            if slides_per_page == 1:
                # 每页PDF一张幻灯片
                self._create_page_slide(prs, page_num, items)
                slide_count += 1
            else:
                # 将一页PDF拆分为多张幻灯片
                self._split_page_to_slides(prs, page_num, items, slides_per_page)
                slide_count += slides_per_page

        # 保存文件
        output_path = os.path.join(self.output_dir, output_filename)
        prs.save(output_path)
        logger.info(f"PPT已保存: {output_path} (共 {slide_count} 张幻灯片)")

        return output_path

    def _create_page_slide(self, prs: Presentation, page_num: int,
                           items: List[Dict[str, Any]]):
        """
        为每页PDF创建一张幻灯片

        Args:
            prs: Presentation对象
            page_num: 页码
            items: 页面元素列表
        """
        # 创建标题+内容布局的幻灯片
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = f"第 {page_num} 页"

        # 收集文本内容
        text_content = []
        has_images = False
        has_tables = False

        for item in items:
            item_type = item["type"]
            content = item.get("content", "")

            if item_type == "text":
                text_content.append(content)

            elif item_type == "image":
                has_images = True

            elif item_type == "table":
                has_tables = True

        # 添加文本内容
        if text_content:
            body = slide.placeholders[1]
            tf = body.text_frame
            tf.clear()

            for i, text in enumerate(text_content):
                if i == 0:
                    p = tf.paragraphs[0]
                else:
                    p = tf.add_paragraph()

                p.text = text
                p.font.size = Pt(16)
                p.space_after = Pt(6)

        # 添加备注
        notes_slide = slide.notes_slide
        notes_text = notes_slide.notes_text_frame
        notes_text.text = f"原始页码: {page_num}\n"
        if has_images:
            notes_text.text += "包含图片\n"
        if has_tables:
            notes_text.text += "包含表格"

    def _split_page_to_slides(self, prs: Presentation, page_num: int,
                              items: List[Dict[str, Any]],
                              max_items_per_slide: int):
        """
        将一页PDF拆分为多张幻灯片

        Args:
            prs: Presentation对象
            page_num: 页码
            items: 页面元素列表
            max_items_per_slide: 每张幻灯片最大元素数
        """
        # 按类型分组
        texts = [item for item in items if item["type"] == "text"]
        images = [item for item in items if item["type"] == "image"]
        tables = [item for item in items if item["type"] == "table"]

        # 创建标题幻灯片
        self.add_title_slide(prs, f"第 {page_num} 页", f"共 {len(texts)} 段文本, {len(images)} 张图片, {len(tables)} 个表格")

        # 文本分组创建幻灯片
        for i in range(0, len(texts), max_items_per_slide):
            text_group = texts[i:i + max_items_per_slide]
            content_lines = [item["content"] for item in text_group]
            self.add_content_slide(prs, f"第 {page_num} 页 - 文本 {i//max_items_per_slide + 1}", content_lines)

        # 图片创建幻灯片
        for i, image in enumerate(images):
            self.add_image_slide(prs, f"第 {page_num} 页 - 图片 {i + 1}",
                                 image.get("image_path", ""),
                                 image.get("content", ""))

        # 表格创建幻灯片
        for i, table in enumerate(tables):
            self.add_table_slide(prs, f"第 {page_num} 页 - 表格 {i + 1}",
                                 table.get("html", ""))

    def generate_summary_ppt(self, result: MinerUResult,
                             output_filename: str = "summary.pptx",
                             title: str = "文档摘要") -> str:
        """
        生成摘要版PPT（只包含标题和关键内容）

        Args:
            result: MinerUResult对象
            output_filename: 输出文件名
            title: 标题

        Returns:
            输出文件路径
        """
        logger.info("生成摘要版PPT")

        prs = self.create_presentation(title)

        structure = result.get_structure_text()

        # 统计信息
        total_pages = len(structure)
        total_texts = sum(len(page["items"]) for page in structure)

        # 添加统计页
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = "文档统计"
        body = slide.placeholders[1]
        body.text = f"总页数: {total_pages}\n"
        body.text += f"总元素数: {total_texts}\n"
        body.text += f"解析类型: {result.parse_type}"

        # 为每页添加摘要
        for page_data in structure:
            page_num = page_data["page"]
            items = page_data["items"]

            # 只提取标题（layout为title的文本）
            titles = [item for item in items
                     if item["type"] == "text" and item.get("layout") == "title"]

            if titles:
                content_lines = [item["content"] for item in titles]
                self.add_content_slide(prs, f"第 {page_num} 页标题", content_lines)

        output_path = os.path.join(self.output_dir, output_filename)
        prs.save(output_path)
        logger.info(f"摘要PPT已保存: {output_path}")

        return output_path

    def generate_from_file(self, json_path: str,
                           output_filename: str = None,
                           title: str = None) -> str:
        """
        从JSON文件生成PPT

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
            output_filename = os.path.splitext(os.path.basename(json_path))[0] + ".pptx"

        return self.generate_from_result(result, output_filename, title)

    def apply_theme(self, prs: Presentation, theme_name: str):
        """
        应用主题

        Args:
            prs: Presentation对象
            theme_name: 主题名称
        """
        if theme_name in self.COLOR_SCHEMES:
            colors = self.COLOR_SCHEMES[theme_name]
            # 可以在这里添加更多主题样式设置
            logger.info(f"应用主题: {theme_name}")
