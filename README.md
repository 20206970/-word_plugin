# 本科毕业论文格式化工具

基于 GB/T 7713.1-2006《学位论文编写规则》及 GB/T 7714-2015《参考文献著录规则》的 Word 文档自动格式化工具。

## 功能特性

| 功能 | 描述 |
|------|------|
| **F1 页面设置** | A4 纸张、页边距（2.5/2.5/3.0/2.5cm）、固定值 23 磅 |
| **F2 字体格式化** | 中英文字体自动识别（宋体/Times New Roman） |
| **F3 标题层级** | 一~四级标题识别、分页符、编号格式 |
| **F4 三线表** | 表格边框转换、表题编号 |
| **F5 插图** | 图片居中、图题编号 |
| **F6 公式编号** | 公式编号（可选，默认关闭） |
| **F7 参考文献** | 自动补充序号、悬挂缩进 |
| **F8 摘要与关键词** | 中英文摘要格式化 |
| **页眉/页码** | 自动设置页眉内容和页码格式 |
| **目录/代码/致谢** | 格式化支持 |

## 安装

```bash
pip install -r requirements.txt
```

依赖：
- python-docx >= 1.1.0
- lxml >= 4.9.0
- PySide6 >= 6.6.0 (GUI 可选)
- pytest >= 7.0 (测试)

## 使用方法

### 命令行

```bash
# 全文格式化
python main.py input.docx --format

# 指定输出文件
python main.py input.docx --format -o output.docx

# 仅检测格式问题
python main.py input.docx --detect

# 批量三线表转换（原有功能）
python main.py input.docx
python ./docs/ --batch
```

### GUI 图形界面

```bash
python app_gui.py
```

## 项目结构

```
word_plugin/
├── main.py              # CLI 入口
├── app_gui.py           # GUI 入口
├── requirements.txt     # 依赖
├── formatter/           # 核心格式化模块
│   ├── config.py        # 格式规范常量
│   ├── pipeline.py      # 格式化流水线
│   ├── detector.py      # 格式检测器
│   ├── page_formatter.py   # F1 页面设置
│   ├── font_formatter.py   # F2 字体
│   ├── heading_formatter.py # F3 标题
│   ├── table_formatter.py  # F4 三线表
│   ├── figure_formatter.py # F5 插图
│   ├── formula_formatter.py # F6 公式
│   ├── reference_formatter.py # F7 参考文献
│   ├── abstract_formatter.py # F8 摘要
│   ├── header_formatter.py  # 页眉
│   ├── footer_formatter.py  # 页码
│   ├── toc_formatter.py     # 目录
│   ├── code_formatter.py    # 代码
│   └── acknowledgement_formatter.py # 致谢
├── three_line_table/    # 三线表底层逻辑
└── tests/                 #单元测试
```

## 测试

```bash
# 运行所有测试
pytest tests/ -v

# 运行特定测试
pytest tests/test_converter.py -v
```

## 许可证

MIT License