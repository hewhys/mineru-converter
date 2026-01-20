"""
MineRU结果转换器 - 主程序
将MinerU输出的JSON文件转换为Word或PPT
"""

import os
import sys
import argparse
from loguru import logger
from typing import List, Optional
from pathlib import Path

# 添加当前目录到路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from models import MinerUResult
from word_generator import WordGenerator
from ppt_generator import PPTGenerator


def setup_logging(log_dir: str = "logs"):
    """配置日志"""
    os.makedirs(log_dir, exist_ok=True)
    logger.remove()
    logger.add(
        os.path.join(log_dir, "converter_{time:YYYY-MM-DD}.log"),
        rotation="1 day",
        retention="7 days",
        level="INFO"
    )
    logger.add(sys.stdout, level="INFO")


class MinerUConverter:
    """MineRU结果转换器"""

    def __init__(self, output_dir: str = "output"):
        """
        初始化转换器

        Args:
            output_dir: 输出目录
        """
        self.output_dir = output_dir
        os.makedirs(output_dir, exist_ok=True)

        # 初始化生成器
        self.word_generator = WordGenerator(output_dir)
        self.ppt_generator = PPTGenerator(output_dir)

    def convert_to_word(self, json_path: str,
                        output_filename: str = None,
                        title: str = None,
                        include_images: bool = True) -> str:
        """
        转换为Word文档

        Args:
            json_path: JSON文件路径
            output_filename: 输出文件名
            title: 文档标题
            include_images: 是否包含图片

        Returns:
            输出文件路径
        """
        logger.info(f"转换为Word: {json_path}")

        # 加载解析结果
        result = MinerUResult.load_from_json(json_path)

        # 生成文件名
        if output_filename is None:
            output_filename = os.path.splitext(os.path.basename(json_path))[0] + ".docx"

        # 生成文档
        if include_images:
            return self.word_generator.generate_from_result(
                result, output_filename, title
            )
        else:
            return self.word_generator.generate_simple_text(
                result, output_filename, title or "MinerU转换文档"
            )

    def convert_to_ppt(self, json_path: str,
                       output_filename: str = None,
                       title: str = None,
                       slides_per_page: int = 1) -> str:
        """
        转换为PPT

        Args:
            json_path: JSON文件路径
            output_filename: 输出文件名
            title: 演示文稿标题
            slides_per_page: 每页PDF生成的幻灯片数量

        Returns:
            输出文件路径
        """
        logger.info(f"转换为PPT: {json_path}")

        # 加载解析结果
        result = MinerUResult.load_from_json(json_path)

        # 生成文件名
        if output_filename is None:
            output_filename = os.path.splitext(os.path.basename(json_path))[0] + ".pptx"

        # 生成PPT
        return self.ppt_generator.generate_from_result(
            result, output_filename, title, slides_per_page
        )

    def convert_to_summary_ppt(self, json_path: str,
                                output_filename: str = None,
                                title: str = "文档摘要") -> str:
        """
        转换为摘要版PPT

        Args:
            json_path: JSON文件路径
            output_filename: 输出文件名
            title: 演示文稿标题

        Returns:
            输出文件路径
        """
        logger.info(f"转换为摘要PPT: {json_path}")

        result = MinerUResult.load_from_json(json_path)

        if output_filename is None:
            output_filename = os.path.splitext(os.path.basename(json_path))[0] + "_summary.pptx"

        return self.ppt_generator.generate_summary_ppt(
            result, output_filename, title
        )

    def convert_all(self, json_path: str,
                    formats: List[str] = ["word", "ppt"],
                    output_dir: str = None) -> dict:
        """
        转换为所有指定格式

        Args:
            json_path: JSON文件路径
            formats: 格式列表
            output_dir: 输出目录

        Returns:
            结果字典
        """
        results = {}

        if output_dir:
            self.output_dir = output_dir
            os.makedirs(output_dir, exist_ok=True)
            self.word_generator = WordGenerator(output_dir)
            self.ppt_generator = PPTGenerator(output_dir)

        base_name = os.path.splitext(os.path.basename(json_path))[0]

        if "word" in formats:
            try:
                results["word"] = self.convert_to_word(json_path)
                logger.info(f"Word生成成功: {results['word']}")
            except Exception as e:
                logger.error(f"Word生成失败: {e}")
                results["word"] = str(e)

        if "ppt" in formats:
            try:
                results["ppt"] = self.convert_to_ppt(json_path)
                logger.info(f"PPT生成成功: {results['ppt']}")
            except Exception as e:
                logger.error(f"PPT生成失败: {e}")
                results["ppt"] = str(e)

        if "summary" in formats:
            try:
                results["summary"] = self.convert_to_summary_ppt(json_path)
                logger.info(f"摘要PPT生成成功: {results['summary']}")
            except Exception as e:
                logger.error(f"摘要PPT生成失败: {e}")
                results["summary"] = str(e)

        return results


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description="MineRU结果转换器 - 将JSON转换为Word或PPT",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  # 转换为Word
  python main.py input.json -f word

  # 转换为PPT
  python main.py input.json -f ppt

  # 转换为所有格式
  python main.py input.json -f all

  # 指定输出路径
  python main.py input.json -o output.pptx

  # 生成摘要PPT
  python main.py input.json --summary
        """
    )

    parser.add_argument("input", help="输入JSON文件路径")
    parser.add_argument("-f", "--format", choices=["word", "ppt", "all"],
                        default="all", help="输出格式")
    parser.add_argument("-o", "--output", help="输出文件路径")
    parser.add_argument("-t", "--title", help="文档标题")
    parser.add_argument("-s", "--slides-per-page", type=int, default=1,
                        help="每页PDF生成的幻灯片数量 (默认: 1)")
    parser.add_argument("--summary", action="store_true",
                        help="生成摘要版PPT")
    parser.add_argument("--no-images", action="store_true",
                        help="Word文档不包含图片")
    parser.add_argument("-v", "--verbose", action="store_true",
                        help="显示详细日志")

    args = parser.parse_args()

    # 配置日志
    log_level = "DEBUG" if args.verbose else "INFO"
    setup_logging()
    logger.remove()
    logger.add(sys.stdout, level=log_level)

    # 检查输入文件
    if not os.path.exists(args.input):
        logger.error(f"输入文件不存在: {args.input}")
        sys.exit(1)

    # 创建转换器
    converter = MinerUConverter()

    # 确定输出格式
    if args.format == "all":
        formats = ["word", "ppt"]
        if args.summary:
            formats.append("summary")
    else:
        formats = [args.format]
        if args.summary and args.format == "ppt":
            formats.append("summary")

    try:
        # 执行转换
        results = converter.convert_all(
            args.input,
            formats=formats,
            output_dir=args.output if args.output else None
        )

        # 打印结果
        print("\n" + "="*50)
        print("转换完成!")
        print("="*50)

        for fmt, path in results.items():
            if os.path.exists(str(path)):
                print(f"✓ {fmt.upper()}: {path}")
            else:
                print(f"✗ {fmt.upper()}: 失败 - {path}")

    except Exception as e:
        logger.error(f"转换失败: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
