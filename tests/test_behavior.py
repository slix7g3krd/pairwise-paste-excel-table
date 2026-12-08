"""六个需求的端到端行为测试（不替代 test_pasteexcel.py 的契约测试）。"""

import pytest

import web.pasteexcel as pex

HTML = """<table>
<tr>
  <th style="font-weight:bold;background-color:#dbe5f1;border:1px solid #000;
             font-family:Arial;font-size:11pt">名称</th>
  <th style="font-family:Arial;font-size:11pt;border:none">数量</th>
</tr>
<tr>
  <td style="font-weight:700;color:#333;padding:2px">A</td>
  <td style="text-align:right">3</td>
</tr>
</table>"""


def test_structure_uses_table_cells_instead_of_one_cell():
    parsed = pex.pex_structure_parse({"text/html": HTML})
    assert parsed["row_count"] == 2
    assert parsed["column_count"] == 2
    assert parsed["rows"][0][0]["text"] == "名称"
    assert parsed["source_kind"] == "html"


def test_structure_accepts_excel_tsv():
    parsed = pex.pex_structure_parse({"text/plain": "名称\t数量\nA\t3"})
    assert parsed["row_count"] == 2
    assert parsed["column_count"] == 2
    assert parsed["rows"][1] == [
        {"text": "A", "style": {}, "colspan": 1, "rowspan": 1,
         "header": False, "dropped": []},
        {"text": "3", "style": {}, "colspan": 1, "rowspan": 1,
         "header": False, "dropped": []},
    ]


def test_minimal_style_keeps_header_weight_background_and_border():
    styled = pex.pex_minimal_style({"text/html": HTML})
    header = styled["styles"][0]
    assert header["bold"] is True
    assert header["background"] == "#dbe5f1"
    assert header["border"] is True
    assert {"font-family", "font-size"} <= set(styled["dropped"])
    # 非最小样式（颜色、内边距）被丢弃，但仍然恢复了加粗/对齐。
    second_row = styled["styles"][2:]
    assert second_row[0]["bold"] is True
    assert second_row[1]["align"] == "right"
    assert "color" in styled["dropped"]
    assert "padding" in styled["dropped"]


def test_minimal_style_accepts_dict_style_and_drops_noise():
    styled = pex.pex_minimal_style(
        [[{"text": "x", "style": {"fontWeight": "bold", "color": "red",
                                   "fontSize": "18px"}}]]
    )
    assert styled["styles"][0] == {"bold": True}
    assert styled["restored_count"] == 1


def test_chunk_render_splits_large_table_and_bounds_each_chunk():
    rows = [["r%d-c%d" % (r, c) for c in range(40)] for r in range(5000)]
    rendered = pex.pex_chunk_render(rows, {"chunk_size": 250})
    assert rendered["chunk_count"] == 20
    assert rendered["virtualized"] is True
    assert all(chunk["row_count"] <= 250 for chunk in rendered["chunks"])
    assert rendered["chunks"][0]["row_start"] == 0
    assert rendered["chunks"][-1]["row_end"] == 5000


def test_chunk_render_defaults_trigger_virtualization_for_large_tables():
    rendered = pex.pex_chunk_render([["x"]] * 10000)
    assert rendered["virtualized"] is True
    assert rendered["chunk_count"] == 100


def test_block_undo_is_single_atomic_operation_regardless_of_rows():
    big = [["x"] * 10 for _ in range(300)]
    undo = pex.pex_block_undo(big)
    assert undo["atomic"] is True
    assert undo["undo_steps"] == 1
    assert undo["block"]["kind"] == "insert_table"
    assert len(undo["operations"]) == 1


def test_block_undo_is_stable_and_replayable():
    doc = pex.build_pasteexcel({"text/html": HTML})
    replay = pex.replay_pasteexcel(doc)
    assert replay["step_count"] == 1
    assert replay["events"][0]["op"] == "insert_table"
    assert replay["table_hash"] == doc["undo"]["table_hash"]


def test_span_restore_uses_regions_and_does_not_duplicate_covered_cells():
    html = """<table>
    <tr><td rowspan="2">纵向合并</td><td>B1</td><td>C1</td></tr>
    <tr><td colspan="2">横向合并</td></tr>
    </table>"""
    spans = pex.pex_span_restore({"text/html": html})
    merged = spans["merged"]
    assert [(m["row"], m["col"], m["rowspan"], m["colspan"]) for m in merged] == [
        (0, 0, 2, 1),
        (1, 1, 1, 2),
    ]
    # 被覆盖格只存在于区域中，不重复成为独立区域。
    assert spans["region_count"] == 4
    assert spans["width"] == 3
    assert spans["height"] == 2


def test_span_render_skips_covered_positions():
    html = '<table><tr><td rowspan="2">A</td><td>B</td></tr><tr><td>C</td></tr></table>'
    rendered = pex.pex_chunk_render({"text/html": html})
    html_out = rendered["chunks"][0]["html"]
    assert html_out.count("<td") == 3
    assert 'rowspan="2"' in html_out
    assert "A" in html_out and "B" in html_out and "C" in html_out


def test_chunk_boundaries_keep_rowspans_whole():
    html = ('<table><tr><td>0</td></tr><tr><td>1</td></tr>'
            '<tr><td rowspan="3">A</td></tr><tr><td>3</td></tr>'
            '<tr><td>4</td></tr><tr><td>5</td></tr></table>')
    rendered = pex.pex_chunk_render({"text/html": html}, {"chunk_size": 3})
    assert rendered["cross_boundary_spans"] == 0
    # 块按行连续、无重叠、覆盖全部行。
    spans = [(chunk["row_start"], chunk["row_end"]) for chunk in rendered["chunks"]]
    assert spans[0][0] == 0
    assert all(a[1] == b[0] for a, b in zip(spans, spans[1:]))
    assert spans[-1][1] == 6
    for chunk in rendered["chunks"]:
        import re
        for rowspan in re.findall(r'rowspan="(\d+)"', chunk["html"]):
            assert int(rowspan) <= chunk["row_count"]


def test_plain_fallback_for_unsupported_and_empty_payloads():
    assert pex.pex_plain_fallback({"text/plain": "a\tb\n1\t2"})["text"] == "a\tb\n1\t2"
    empty = pex.fallback_pasteexcel({})
    assert empty["use_plain"] is True
    assert empty["reason"] == "empty_table"
    supported = pex.fallback_pasteexcel({"text/html": HTML})
    assert supported["use_plain"] is False
    assert supported["table_available"] is True


def test_plain_fallback_keeps_multiline_cells_readable():
    text = pex.pex_plain_fallback({"text/html": HTML})["text"]
    assert text.splitlines() == ["名称\t数量", "A\t3"]


def test_render_pipeline_combines_all_requirements():
    rendered = pex.render_pasteexcel({"text/html": HTML}, {"chunk_size": 1})
    assert rendered["document"]["spans"]["merged_count"] == 0
    assert rendered["document"]["undo"]["undo_steps"] == 1
    assert rendered["chunk_count"] == 2
    assert rendered["document"]["style"]["restored_count"] >= 2


def test_loading_prefers_html_table_over_plain_text():
    loaded = pex.load_pasteexcel({"text/html": HTML, "text/plain": "one\ttwo"})
    assert loaded["source"] == "text/html"
    assert loaded["row_count"] == 2


@pytest.mark.parametrize("payload", [None, {}, [], "", {"text/html": "<table><tr>"}])
def test_invalid_payloads_degrade_instead_of_crashing(payload):
    assert pex.validate_pasteexcel(payload) is not None
    assert pex.fallback_pasteexcel(payload)["use_plain"] is True
    assert pex.render_pasteexcel(payload)["complete"] is True


def test_plain_string_is_kept_as_one_cell_table():
    # 非表格的纯文本不丢内容，作为 1×1 表格/纯文本保留。
    parsed = pex.pex_structure_parse("garbage")
    assert parsed["row_count"] == 1
    assert parsed["rows"][0][0]["text"] == "garbage"
    assert pex.pex_plain_fallback("garbage")["text"] == "garbage"


def test_metrics_and_audit_are_deterministic():
    payload = {"text/html": HTML}
    first = pex.metrics_pasteexcel(payload)
    assert first == pex.metrics_pasteexcel(payload)
    assert pex.determinism_pasteexcel(payload) == pex.determinism_pasteexcel(payload)

    audit = pex.audit_pasteexcel(payload)
    codes = [event["code"] for event in audit["events"]]
    assert {"PEX_LOAD", "PEX_STRUCTURE", "PEX_MINIMAL_STYLE", "PEX_SPAN_RESTORE",
            "PEX_CHUNK_RENDER", "PEX_BLOCK_UNDO", "PEX_VALIDATE",
            "PEX_FALLBACK"} <= set(codes)
    assert audit["audit_id"] == "audit-" + audit["table_hash"][:12]
