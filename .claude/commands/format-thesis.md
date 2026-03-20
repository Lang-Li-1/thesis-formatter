# 毕业论文一键排版

对指定的毕业论文 .docx 文件进行一键排版，包括正文格式化、目录生成、参考文献添加、目录缩进修复。

## 执行步骤

1. **确认输入文件**：用户需要通过 `$ARGUMENTS` 提供 .docx 文件路径。如果未提供，请询问用户。

2. **检查依赖**：
   ```bash
   pip3 install python-docx lxml -q 2>/dev/null
   ```

3. **定位脚本**：脚本位于本项目根目录下的 `thesis_formatter.py`。通过以下方式查找：
   ```bash
   # 查找项目中的脚本
   SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")/../.." && pwd)"
   SCRIPT="$SCRIPT_DIR/thesis_formatter.py"
   ```
   如果在项目目录外使用，可通过 `which thesis_formatter.py` 或在 PATH 中查找。

4. **解析参数**：`$ARGUMENTS` 可能包含以下内容：
   - 文件路径（必须）
   - `--only format|toc|references|fix-toc` — 仅运行某个模块
   - `--refs references.json` — 指定参考文献配置文件
   - `--output 输出路径.docx` — 指定输出路径

5. **执行排版**：
   ```bash
   python3 "$SCRIPT" --input "$ARGUMENTS"
   ```

6. **报告结果**：
   - 告知排版完成及输出文件路径
   - 提醒：目录页码为估算值，需在 Word 中按 Ctrl+A 全选后按 F9 更新域
   - 提醒：检查图表编号是否连续

## 模块说明

| 模块 | 功能 | 命令 |
|------|------|------|
| format | 正文格式化（字体、行距、图表等） | `--only format` |
| toc | 生成目录页 | `--only toc` |
| references | 添加参考文献和交叉引用 | `--only references --refs refs.json` |
| fix-toc | 修复目录悬挂缩进 | `--only fix-toc` |

## 排版规范

- **页面**: A4, 上下 2.54cm, 左右 3.17cm
- **一级标题**: 三号黑体加粗, 居中, 前分页
- **二级标题**: 小四号黑体加粗, 左对齐
- **三级标题**: 小四号黑体, 左对齐
- **正文**: 小四号宋体, 两端对齐, 首行缩进 2 字符, 1.5 倍行距
- **图标题**: 五号宋体, 居中
- **表标题**: 五号黑体加粗, 居中
- **表格**: 三线表样式
- **参考文献**: GB/T 7714-2015 格式, 悬挂缩进
