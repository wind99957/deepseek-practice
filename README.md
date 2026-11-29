# deepseek练习

个人练习与工具脚本集合：文档生成、图表绘制、数据抓取等。

## 目录结构

| 路径 | 说明 |
| --- | --- |
| `src/` | 文档生成脚本（docx） |
| `_tools/` | 辅助工具：B 站数据抓取与校验 |
| `self_portrait*.py` | 人像生成脚本及迭代版本 |
| `build_*.py` | PPT 幻灯片生成脚本 |

## 环境

- Python 3
- 依赖：`python-docx`、`python-pptx`、`requests`、`Pillow`

## 使用

```bash
pip install python-docx python-pptx requests pillow
python build_parent_meeting_deck.py
```

## 说明

生成物（`.docx` / `.pptx` / `.png`）为二进制文件，Git 无法做增量存储，
频繁修改时请留意仓库体积。
