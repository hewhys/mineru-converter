"""
测试脚本
演示如何使用MineRU结果转换器
"""

import os
import sys
from pathlib import Path

# 添加项目路径
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from models import MinerUResult, ContentBlock, PageInfo, Span
from word_generator import WordGenerator
from ppt_generator import PPTGenerator


def create_sample_json():
    """创建示例JSON文件用于测试"""
    sample_data = {
        "pdf_info": [
            {
                "0": [
                    {
                        "type": "text",
                        "layout": "title",
                        "value": "示例文档标题",
                        "span": [
                            {
                                "type": "text",
                                "layout": "title",
                                "value": "示例文档标题",
                                "score": 0.99,
                                "coordinates": [[100, 50], [400, 50], [400, 80], [100, 80]],
                                "id": 0
                            }
                        ],
                        "score": 0.99
                    }
                ],
                "1": [
                    {
                        "type": "text",
                        "layout": "text",
                        "value": "这是一个示例段落，展示MinerU结果转换器的功能。",
                        "span": [
                            {
                                "type": "text",
                                "layout": "text",
                                "value": "这是一个示例段落，展示MinerU结果转换器的功能。",
                                "score": 0.98,
                                "coordinates": [[50, 100], [500, 100], [500, 130], [50, 130]],
                                "id": 0
                            }
                        ],
                        "score": 0.98
                    },
                    {
                        "type": "text",
                        "layout": "text",
                        "value": "第二个段落，包含更多内容，用于测试多段落处理。",
                        "span": [
                            {
                                "type": "text",
                                "layout": "text",
                                "value": "第二个段落，包含更多内容，用于测试多段落处理。",
                                "score": 0.97,
                                "coordinates": [[50, 140], [500, 140], [500, 170], [50, 170]],
                                "id": 1
                            }
                        ],
                        "score": 0.97
                    }
                ],
                "3": [
                    {
                        "type": "table",
                        "layout": "table",
                        "value": "",
                        "html": "<table><tr><th>姓名</th><th>年龄</th></tr><tr><td>张三</td><td>25</td></tr><tr><td>李四</td><td>30</td></tr></table>",
                        "span": [
                            {
                                "type": "table",
                                "layout": "table",
                                "value": "",
                                "score": 0.96,
                                "coordinates": [[50, 200], [500, 200], [500, 300], [50, 300]],
                                "id": 0
                            }
                        ],
                        "score": 0.96
                    }
                ]
            },
            {
                "0": [
                    {
                        "type": "text",
                        "layout": "title",
                        "value": "第二页标题",
                        "span": [
                            {
                                "type": "text",
                                "layout": "title",
                                "value": "第二页标题",
                                "score": 0.99,
                                "coordinates": [[100, 50], [400, 50], [400, 80], [100, 80]],
                                "id": 0
                            }
                        ],
                        "score": 0.99
                    }
                ],
                "1": [
                    {
                        "type": "text",
                        "layout": "text",
                        "value": "第二页的内容，包含一些示例文本。",
                        "span": [
                            {
                                "type": "text",
                                "layout": "text",
                                "value": "第二页的内容，包含一些示例文本。",
                                "score": 0.98,
                                "coordinates": [[50, 100], [500, 100], [500, 130], [50, 130]],
                                "id": 0
                            }
                        ],
                        "score": 0.98
                    }
                ]
            }
        ],
        "_parse_type": "txt"
    }

    return sample_data


def test_models():
    """测试数据模型"""
    print("=" * 60)
    print("测试数据模型")
    print("=" * 60)

    # 创建示例数据
    sample_data = create_sample_json()

    # 解析
    result = MinerUResult.from_dict(sample_data)

    # 测试方法
    print(f"✓ 解析成功，共 {len(result.pdf_info)} 页")
    print(f"✓ 解析类型: {result.parse_type}")
    print(f"✓ 全部文本: {result.get_all_text()[:50]}...")
    print(f"✓ 结构化数据: {len(result.get_structure_text())} 页")

    # 保存
    test_json_path = "test_output/sample_data.json"
    result.save_to_json(test_json_path)
    print(f"✓ 已保存测试JSON: {test_json_path}")

    # 加载
    loaded = MinerUResult.load_from_json(test_json_path)
    print(f"✓ 加载成功: {len(loaded.pdf_info)} 页")

    return test_json_path


def test_word_generator(json_path: str):
    """测试Word生成器"""
    print("\n" + "=" * 60)
    print("测试Word生成器")
    print("=" * 60)

    generator = WordGenerator("test_output")

    # 生成普通Word
    word_path = generator.generate_from_result(
        MinerUResult.load_from_json(json_path),
        "test_document.docx",
        "测试文档"
    )
    print(f"✓ Word文档生成成功: {word_path}")

    # 生成简单Word
    simple_word_path = generator.generate_simple_text(
        MinerUResult.load_from_json(json_path),
        "test_simple.docx",
        "简单版测试文档"
    )
    print(f"✓ 简单Word文档生成成功: {simple_word_path}")

    return word_path


def test_ppt_generator(json_path: str):
    """测试PPT生成器"""
    print("\n" + "=" * 60)
    print("测试PPT生成器")
    print("=" * 60)

    generator = PPTGenerator("test_output")

    # 生成普通PPT
    ppt_path = generator.generate_from_result(
        MinerUResult.load_from_json(json_path),
        "test_presentation.pptx",
        "测试演示文稿",
        slides_per_page=1
    )
    print(f"✓ PPT生成成功: {ppt_path}")

    # 生成摘要PPT
    summary_path = generator.generate_summary_ppt(
        MinerUResult.load_from_json(json_path),
        "test_summary.pptx",
        "文档摘要"
    )
    print(f"✓ 摘要PPT生成成功: {summary_path}")

    return ppt_path


def main():
    """主测试函数"""
    # 创建测试输出目录
    os.makedirs("test_output", exist_ok=True)

    try:
        # 测试数据模型
        json_path = test_models()

        # 测试Word生成器
        test_word_generator(json_path)

        # 测试PPT生成器
        test_ppt_generator(json_path)

        print("\n" + "=" * 60)
        print("所有测试通过！")
        print("=" * 60)
        print(f"\n生成的文件在: {os.path.abspath('test_output')}")
        print("可以查看生成的Word和PPT文件来验证效果。")

    except Exception as e:
        print(f"\n测试失败: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()
