import pytest
import web.pasteexcel as mod

CASES = [
    ("pex_structure_parse", (1,)),
    ("pex_minimal_style", (1,)),
    ("pex_chunk_render", (1,)),
    ("pex_block_undo", (1,)),
    ("pex_span_restore", (1,)),
    ("pex_plain_fallback", (1,)),
    ("load_pasteexcel", (1,)),
    ("build_pasteexcel", (1,)),
    ("render_pasteexcel", (1,)),
    ("validate_pasteexcel", (1,)),
    ("metrics_pasteexcel", (1,)),
    ("audit_pasteexcel", (1,)),
    ("fallback_pasteexcel", (1,)),
    ("determinism_pasteexcel", (1,)),
    ("replay_pasteexcel", (1,)),
]

@pytest.mark.parametrize("fn_name,args", CASES)
def test_contract(fn_name, args):
    fn = getattr(mod, fn_name)
    assert fn(*args) is not None
