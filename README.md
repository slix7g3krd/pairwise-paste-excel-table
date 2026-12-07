# pairwise-paste-excel-table

## 领域

应用开发

## 主题

富文本粘贴 Excel 表格

## 说明

粘贴按结构、样式按最小、撤销按整块。

## 目录

- `web/__init__.py`
- `web/pasteexcel.py`：15 个待实现函数，当前全部抛出 `NotImplementedError`
- `tests/test_pasteexcel.py`：15 个参数化用例
- `conftest.py`：把仓库根目录加入 `sys.path`

## 运行

```bash
python -m pytest -q
```

初始状态：15 个用例全部失败。
