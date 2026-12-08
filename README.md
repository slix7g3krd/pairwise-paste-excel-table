# pairwise-paste-excel-table

## 领域

应用开发

## 主题

富文本粘贴 Excel 表格

## 说明

粘贴按结构、样式按最小、撤销按整块。

## 目录

- `web/__init__.py`
- `web/pasteexcel.py`：15 个入口函数的实现
- `tests/test_pasteexcel.py`：15 个参数化契约用例
- `tests/test_behavior.py`：六个需求的行为测试
- `conftest.py`：把仓库根目录加入 `sys.path`

## 实现要点

| 需求 | 入口 | 行为 |
| --- | --- | --- |
| 粘贴按表格结构 | `pex_structure_parse` / `load_pasteexcel` | 解析剪贴板 `text/html` 里的第一张表格；无 HTML 时按 `text/plain` 的制表符/换行分列分行；也接受 `rows`/单元格 dict |
| 样式按最小还原 | `pex_minimal_style` | 只保留加粗、斜体、下划线、删除线、对齐、底色、边框；`font-family`/`font-size`/`color`/`padding` 等进入 `dropped`；`<th>` 与表头默认加粗 |
| 大表按分块渲染 | `pex_chunk_render` | 按行切块（默认 100 行/块），每块独立 HTML；超过 `lazy_threshold`（默认 200 行）标记 `virtualized`；块边界不会拆开跨行合并区域 |
| 撤销按整块操作 | `pex_block_undo` | 一次粘贴只产生一个 `insert_table` 原子操作，`undo_steps == 1`，带表格摘要 |
| 合并按区域还原 | `pex_span_restore` | `rowspan`/`colspan` 表达为矩形区域；被覆盖位置不再重复生成单元格；越界的跨行会被裁剪并记录 issue |
| 粘贴按纯文本兜底 | `pex_plain_fallback` / `fallback_pasteexcel` | 空表、无法识别的载荷或校验出现 error 时退化为制表符分隔纯文本 |

组合入口：`build_pasteexcel`（文档模型）、`render_pasteexcel`（构建 + 分块渲染）、
`validate_pasteexcel`、`metrics_pasteexcel`、`audit_pasteexcel`、
`determinism_pasteexcel`、`replay_pasteexcel`。

所有入口都是纯函数：相同输入得到相同输出，不依赖时间、随机数或外部状态。

## 运行

```bash
python -m pytest -q
```
