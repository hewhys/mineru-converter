"""
MineRU结果转换器 - 数据模型
支持解析MinerU输出的middle.json、content.json等格式
"""

from dataclasses import dataclass, field
from typing import List, Dict, Any, Optional
from enum import Enum
import json


class BlockType(Enum):
    """块类型枚举"""
    TEXT = "text"
    IMAGE = "image"
    TABLE = "table"
    EQUATION = "equation"


class LayoutType(Enum):
    """布局类型枚举"""
    TEXT = "text"
    TITLE = "title"
    TABLE = "table"
    IMAGE = "image"
    EQUATION = "equation"
    CHART = "chart"
    HEADER = "header"
    FOOTER = "footer"
    PAGE_NUMBER = "page_number"
    REFERENCE = "reference"


class BlockLevel(Enum):
    """块级别枚举（一级分类）"""
    PRIMARY_TEXT = "0"      # 一级文本（通常是标题）
    SECONDARY_TEXT = "1"    # 二级文本（正文）
    IMAGE = "2"             # 图片
    TABLE = "3"             # 表格
    EQUATION = "4"          # 公式


@dataclass
class Span:
    """文本片段（最小粒度）"""
    type: str = "text"
    layout: str = "text"
    value: str = ""
    score: float = 0.0
    coordinates: List[List[float]] = field(default_factory=list)
    block_id: int = 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "type": self.type,
            "layout": self.layout,
            "value": self.value,
            "score": self.score,
            "coordinates": self.coordinates,
            "id": self.block_id
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> 'Span':
        return cls(
            type=data.get("type", "text"),
            layout=data.get("layout", "text"),
            value=data.get("value", ""),
            score=data.get("score", 0.0),
            coordinates=data.get("coordinates", []),
            block_id=data.get("id", 0)
        )


@dataclass
class ContentBlock:
    """内容块（二级结构）"""
    block_type: str = "text"
    layout: str = "text"
    value: str = ""
    html: Optional[str] = None
    image_path: Optional[str] = None
    score: float = 0.0
    spans: List[Span] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "type": self.block_type,
            "layout": self.layout,
            "value": self.value,
            "html": self.html,
            "image_path": self.image_path,
            "score": self.score,
            "span": [s.to_dict() for s in self.spans]
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> 'ContentBlock':
        spans = [Span.from_dict(s) for s in data.get("span", [])]
        return cls(
            block_type=data.get("type", "text"),
            layout=data.get("layout", "text"),
            value=data.get("value", ""),
            html=data.get("html"),
            image_path=data.get("image_path"),
            score=data.get("score", 0.0),
            spans=spans
        )

    def get_text_content(self) -> str:
        """获取文本内容"""
        if self.value:
            return self.value
        return " ".join([span.value for span in self.spans if span.value])


@dataclass
class PageInfo:
    """单页信息"""
    page_num: int
    blocks: Dict[str, List[ContentBlock]] = field(default_factory=dict)

    def get_text_blocks(self, level: str = None) -> List[ContentBlock]:
        """获取文本块"""
        if level:
            return self.blocks.get(level, [])
        # 返回所有级别的文本块
        all_texts = []
        for key, blocks in self.blocks.items():
            if key in ["0", "1"]:  # 文本块级别
                all_texts.extend(blocks)
        return all_texts

    def get_images(self) -> List[ContentBlock]:
        """获取图片块"""
        return self.blocks.get("2", [])

    def get_tables(self) -> List[ContentBlock]:
        """获取表格块"""
        return self.blocks.get("3", [])

    def get_equations(self) -> List[ContentBlock]:
        """获取公式块"""
        return self.blocks.get("4", [])

    def to_dict(self) -> Dict[str, Any]:
        return {
            "page_num": self.page_num,
            "blocks": {k: [b.to_dict() for b in v] for k, v in self.blocks.items()}
        }


@dataclass
class MinerUResult:
    """MinerU解析结果"""
    pdf_info: List[PageInfo] = field(default_factory=list)
    parse_type: str = ""  # ocr 或 txt

    def to_dict(self) -> Dict[str, Any]:
        return {
            "pdf_info": [p.to_dict() for p in self.pdf_info],
            "_parse_type": self.parse_type
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> 'MinerUResult':
        result = cls()
        result.parse_type = data.get("_parse_type", "")

        pdf_info_list = data.get("pdf_info", [])
        for page_num, page_data in enumerate(pdf_info_list):
            page_info = PageInfo(page_num=page_num)
            
            # 兼容两种格式：
            # 1. 我们保存的格式: {"page_num": 0, "blocks": {...}}
            # 2. 原始MinerU格式: {"0": [...], "1": [...]}
            if "blocks" in page_data:
                # 我们保存的格式
                for level, blocks in page_data["blocks"].items():
                    if isinstance(blocks, list):
                        page_info.blocks[level] = [
                            ContentBlock.from_dict(b) for b in blocks
                        ]
            else:
                # 原始MinerU格式
                for level, blocks in page_data.items():
                    if isinstance(blocks, list):
                        page_info.blocks[level] = [
                            ContentBlock.from_dict(b) for b in blocks
                        ]
            
            result.pdf_info.append(page_info)

        return result

    def save_to_json(self, filepath: str):
        """保存到JSON文件"""
        with open(filepath, 'w', encoding='utf-8') as f:
            json.dump(self.to_dict(), f, ensure_ascii=False, indent=2)

    @classmethod
    def load_from_json(cls, filepath: str) -> 'MinerUResult':
        """从JSON文件加载"""
        with open(filepath, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return cls.from_dict(data)

    def get_all_text(self) -> str:
        """获取所有文本内容"""
        texts = []
        for page in self.pdf_info:
            for blocks in page.blocks.values():
                for block in blocks:
                    text = block.get_text_content()
                    if text:
                        texts.append(text)
        return "\n\n".join(texts)

    def get_structure_text(self) -> List[Dict[str, Any]]:
        """获取结构化文本列表，用于生成文档"""
        structure = []
        for page in self.pdf_info:
            page_data = {
                "page": page.page_num + 1,
                "items": []
            }

            # 按顺序处理所有块
            for level in ["0", "1", "2", "3", "4"]:
                blocks = page.blocks.get(level, [])
                for block in blocks:
                    item = {
                        "type": block.block_type,
                        "layout": block.layout,
                        "content": block.get_text_content()
                    }

                    # 添加特殊内容
                    if block.block_type == "table" and block.html:
                        item["html"] = block.html
                    elif block.block_type == "image" and block.image_path:
                        item["image_path"] = block.image_path
                    elif block.block_type == "equation" and block.html:
                        item["html"] = block.html

                    page_data["items"].append(item)

            if page_data["items"]:
                structure.append(page_data)

        return structure
