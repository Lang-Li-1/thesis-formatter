# Thesis Formatter - 毕业论文一键排版工具

一键将毕业论文 `.docx` 文件按照高校规范进行自动排版，同时提供 [Claude Code](https://claude.com/claude-code) Skill 集成，支持通过 `/format-thesis` 命令直接调用。

## 功能

| 模块 | 功能 | 说明 |
|------|------|------|
| **正文格式化** | 字体、字号、行距、缩进、页面设置 | 自动识别标题层级、摘要、关键词、图表标题 |
| **图表处理** | 图片缩放、图表标题编号 | 自动补全缺失的图标题，按章节重新编号 |
| **表格格式化** | 三线表样式 | 表头黑体加粗，内容宋体，无竖线 |
| **目录生成** | 三级标题目录、点线前导符 | 自动收集标题，生成带页码的目录页 |
| **参考文献** | GB/T 7714-2015 格式 | 悬挂缩进，上标交叉引用超链接 |
| **目录修复** | 修复 TOC 悬挂缩进 | 自动检测 TOC 样式 ID 并修复 |

## 排版规范

```
页面:       A4, 上下 2.54cm, 左右 3.17cm
一级标题:   三号黑体加粗, 居中, 段前24pt 段后18pt, 前分页
二级标题:   小四号黑体加粗, 左对齐
三级标题:   小四号黑体, 左对齐
正文:       小四号宋体, 两端对齐, 首行缩进2字符, 1.5倍行距
图标题:     五号宋体, 居中
表标题:     五号黑体加粗, 居中
参考文献:   小四号宋体, GB/T 7714-2015, 悬挂缩进1.2cm
```

## 安装

```bash
git clone https://github.com/Lang-Li-1/thesis-formatter.git
cd thesis-formatter
pip install -r requirements.txt
```

## 使用方式

### 命令行

```bash
# 全流程排版（正文 + 目录 + 目录修复）
python thesis_formatter.py -i 论文.docx

# 全流程排版 + 参考文献
python thesis_formatter.py -i 论文.docx -r references.json

# 指定输出文件
python thesis_formatter.py -i 论文.docx -o 排版后.docx

# 仅运行某个模块
python thesis_formatter.py -i 论文.docx --only format       # 仅排版正文
python thesis_formatter.py -i 论文.docx --only toc           # 仅生成目录
python thesis_formatter.py -i 论文.docx --only references -r refs.json  # 仅添加参考文献
python thesis_formatter.py -i 论文.docx --only fix-toc       # 仅修复目录缩进

# 不创建备份
python thesis_formatter.py -i 论文.docx --no-backup
```

### Claude Code Skill

在项目目录下使用 Claude Code 时，可以直接通过 Skill 命令调用：

```
/format-thesis 论文.docx
```

如需全局使用，将 `.claude/commands/format-thesis.md` 复制到 `~/.claude/commands/`。

## 参考文献配置

参考文献通过 JSON 文件配置，格式如下：

```json
{
  "references": [
    "[1]  SMITH J. Title[J]. Journal, 2023, 45(2): 123-145.",
    "[2]  张三. 标题[J]. 期刊, 2022, 44(8): 1680-1695."
  ],
  "citations": [
    {
      "paragraph": 10,
      "ref": 1,
      "reason": "引用说明（可选）"
    }
  ]
}
```

- `references`: 参考文献列表，需符合 GB/T 7714-2015 格式
- `citations`: 交叉引用位置
  - `paragraph`: 目标段落索引（从0开始）
  - `ref`: 引用的参考文献编号
  - `reason`: 引用原因（仅用于记录，不影响输出）

参见 `examples/references.example.json` 获取完整示例。

## 排版后注意事项

1. 在 Word 中打开文件，按 `Ctrl+A` 全选后按 `F9` 更新域
2. 检查目录页码是否正确（工具生成的页码为估算值）
3. 检查图表编号是否连续
4. 确认参考文献交叉引用链接是否正确

## 项目结构

```
thesis-formatter/
├── thesis_formatter.py              # 核心排版脚本
├── requirements.txt                 # Python 依赖
├── LICENSE                          # MIT License
├── README.md                        # 项目说明
├── .claude/
│   └── commands/
│       └── format-thesis.md         # Claude Code Skill 定义
└── examples/
    └── references.example.json      # 参考文献配置示例
```

## License

MIT
