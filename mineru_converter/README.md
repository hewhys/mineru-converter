# MineRU结果转换器

![Python版本](https://img.shields.io/badge/python-3.8+-blue.svg)
![License](https://img.shields.io/badge/license-MIT-green.svg)

将MinerU输出的JSON文件转换为可编辑的Word和PPT文档。

## 作者

- **hewhys** - [GitHub](https://github.com/hewhys)
- **Matrix Agent** - AI开发者

## 许可证

MIT License

## 功能特性

- **Word文档生成**
  - 完整的文档结构保留
  - 支持图片、表格、公式
  - 多种格式选项（纯文本/带图片）
  
- **PPT演示文稿生成**
  - 支持多种分页模式
  - 摘要版PPT生成
  - 多种主题颜色方案

- **灵活的输出**
  - 支持批量转换
  - 自定义文档标题
  - 详细日志记录

## 安装

### 环境要求

- Python 3.8+
- pip 或 conda

### 安装步骤

1. **克隆或下载项目**

2. **安装依赖**
```bash
pip install -r requirements.txt
```

或使用pip安装：

```bash
pip install python-docx python-pptx Pillow loguru beautifulsoup4
```

## 使用方法

### 图形界面（推荐）

```bash
python gui.py
```

启动后：
1. 选择MinerU输出的JSON文件
2. 选择输出目录
3. 配置输出选项
4. 点击"开始转换"

### 命令行

#### 基本用法

```bash
# 转换为Word
python main.py input.json -f word

# 转换为PPT
python main.py input.json -f ppt

# 转换为所有格式
python main.py input.json -f all
```

#### 高级选项

```bash
# 指定输出路径
python main.py input.json -o output.pptx

# 自定义文档标题
python main.py input.json -t "我的文档"

# PPT每页生成多张幻灯片
python main.py input.json -f ppt -s 3

# 生成摘要版PPT
python main.py input.json --summary

# Word不包含图片
python main.py input.json -f word --no-images
```

### Python API

```python
from main import MinerUConverter
from models import MinerUResult

# 创建转换器
converter = MinerUConverter("output_dir")

# 方法1: 从文件转换
converter.convert_to_word("input.json", "output.docx")
converter.convert_to_ppt("input.json", "output.pptx")

# 方法2: 批量转换
results = converter.convert_all(
    "input.json",
    formats=["word", "ppt", "summary"]
)

# 方法3: 高级用法
result = MinerUResult.load_from_json("input.json")
text = result.get_all_text()
structure = result.get_structure_text()
```

## 支持的输入格式

MineRU输出JSON文件，包括：
- `middle.json` - 中间处理结果（完整结构）
- `content.json` - 按阅读顺序的内容列表
- 其他JSON格式的结构化数据

### JSON结构

```json
{
  "pdf_info": [
    {
      "0": [...],  // 一级文本块
      "1": [...],  // 二级文本块
      "2": [...],  // 图片块
      "3": [...],  // 表格块
      "4": [...]   // 公式块
    }
  ],
  "_parse_type": "ocr|txt"
}
```

## 输出格式

### Word文档 (.docx)
- 完整的页面结构
- 文本、标题、段落
- 图片和表格
- 公式（作为文本显示）

### PPT演示文稿 (.pptx)
- 每页PDF可生成1-5张幻灯片
- 标题页、内容页、图片页、表格页
- 摘要版PPT（只包含标题）
- 多种颜色主题

## 项目结构

```
mineru_converter/
├── __init__.py           # 包初始化
├── main.py              # 命令行入口
├── gui.py               # 图形界面
├── models.py            # 数据模型
├── word_generator.py    # Word生成器
├── ppt_generator.py     # PPT生成器
├── requirements.txt     # 依赖列表
├── README.md            # 说明文档
└── output/              # 输出目录
```

## 高级配置

### 颜色主题

PPT生成器支持多种颜色主题：

```python
from ppt_generator import PPTGenerator

# 使用深色主题
generator = PPTGenerator(color_scheme="dark")

# 使用商务主题
generator = PPTGenerator(color_scheme="business")
```

可用主题：`default`, `dark`, `business`, `blue`

### 日志配置

```python
from loguru import logger

# 自定义日志
logger.add("converter.log", rotation="1 day", retention="7 days")
```

## 常见问题

### 1. 转换失败

**问题**: 提示JSON文件不存在或格式错误
**解决**: 
- 确保使用MinerU最新版本生成的JSON
- 检查JSON文件完整性

### 2. 图片无法显示

**问题**: Word/PPT中的图片丢失
**解决**:
- 确保JSON中包含正确的`image_path`
- 检查图片文件是否存在于指定路径
- 使用GUI界面可自动处理相对路径

### 3. 表格格式错乱

**问题**: 表格显示不正确
**解决**:
- 复杂的合并单元格可能显示不完整
- 建议查看原JSON中的`html`字段获取完整表格信息

## 版本历史

- **v1.0.0** (2024-01)
  - 初始版本发布
  - 支持Word和PPT生成
  - 图形界面和命令行双模式
  - 多种输出选项

## 许可证

MIT License

## 贡献

欢迎提交Issue和Pull Request！
