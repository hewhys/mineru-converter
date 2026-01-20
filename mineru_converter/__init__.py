"""
MineRU结果转换器
将MinerU输出的JSON文件转换为Word和PPT文档
"""

__version__ = "1.0.0"
__author__ = "Matrix Agent"

from .models import MinerUResult, ContentBlock, PageInfo, Span
from .word_generator import WordGenerator
from .ppt_generator import PPTGenerator
from .main import MinerUConverter

__all__ = [
    'MinerUResult',
    'ContentBlock',
    'PageInfo',
    'Span',
    'WordGenerator',
    'PPTGenerator',
    'MinerUConverter'
]
