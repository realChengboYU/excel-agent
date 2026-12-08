"""Tests for the declarative spreadsheet tools in agent_graph.tools."""
import pytest

from agent_graph import tools


def _call(fn, *args, **kwargs):
    """Invoke a @tool's underlying function (StructuredTool is not directly callable)."""
    return fn.func(*args, **kwargs)


def test_set_range_valid():
    assert _call(tools.set_range, 0, "A1", [["a", 1]]).startswith("OK:")


def test_set_range_invalid_start():
    with pytest.raises(ValueError):
        _call(tools.set_range, 0, "not-a-cell", [["a"]])


def test_clear_cells_valid():
    assert _call(tools.clear_cells, 0, "A1:B2").startswith("OK:")


def test_clear_cells_invalid_range():
    with pytest.raises(ValueError):
        _call(tools.clear_cells, 0, "A")


def test_add_column_valid():
    assert _call(tools.add_column, 0, "B", ["x", "y"]).startswith("OK:")


def test_add_column_invalid():
    with pytest.raises(ValueError):
        _call(tools.add_column, 0, "11", None)


def test_delete_column_valid():
    assert _call(tools.delete_column, 0, "B").startswith("OK:")


def test_delete_column_invalid():
    with pytest.raises(ValueError):
        _call(tools.delete_column, 0, "1")


def test_format_cells_valid():
    assert _call(tools.format_cells, 0, "A1:B2", {"bold": True}).startswith("OK:")


def test_format_cells_empty_format():
    assert _call(tools.format_cells, 0, "A1", {}).startswith("OK:")


def test_set_formula_valid():
    assert _call(tools.set_formula, 0, "C1", "SUM(A1:B1)").startswith("OK:")


def test_set_formula_invalid_cell():
    with pytest.raises(ValueError):
        _call(tools.set_formula, 0, "1A", "SUM(A1:B1)")


def test_get_sheet_data_no_snapshot():
    out = _call(tools.get_sheet_data, 0, config={})
    assert "no snapshot" in out


def test_get_sheet_data_with_snapshot():
    cfg = {"configurable": {"table": {"sheets": [{"name": "S", "rows": [[1, 2], [3, 4]]}]}}}
    out = _call(tools.get_sheet_data, 0, config=cfg)
    assert "1" in out and "3" in out


def test_summarize_sheet_no_snapshot():
    out = _call(tools.summarize_sheet, 0, config={})
    assert "no snapshot" in out


def test_summarize_sheet_numeric_stats():
    cfg = {"configurable": {"table": {"sheets": [{"name": "S", "rows": [
        ["Name", "Age"], ["Ada", 36], ["Linus", 55],
    ]}]}}}
    out = _call(tools.summarize_sheet, 0, config=cfg)
    assert "Age" in out
    assert "min=36" in out and "max=55" in out and "sum=91" in out


def test_summarize_sheet_non_numeric_only():
    cfg = {"configurable": {"table": {"sheets": [{"name": "S", "rows": [
        ["Name"], ["Ada"], ["Linus"],
    ]}]}}}
    out = _call(tools.summarize_sheet, 0, config=cfg)
    assert "no numeric columns" in out


def test_summarize_sheet_invalid_sheet():
    with pytest.raises(ValueError):
        _call(tools.summarize_sheet, "", config={"configurable": {"table": {"sheets": []}}})


def test_create_sheet_valid():
    assert _call(tools.create_sheet, "New").startswith("OK:")


def test_create_sheet_empty_name():
    with pytest.raises(ValueError):
        _call(tools.create_sheet, "   ")


def test_activate_sheet_valid():
    assert _call(tools.activate_sheet, 0).startswith("OK:")


def test_rename_sheet_valid():
    assert _call(tools.rename_sheet, 0, "Renamed").startswith("OK:")


def test_duplicate_sheet_valid():
    assert _call(tools.duplicate_sheet, 0, "Copy").startswith("OK:")


def test_delete_sheet_valid():
    assert _call(tools.delete_sheet, 0).startswith("OK:")


def test_create_chart_valid():
    assert _call(tools.create_chart, 0, "bar", "A", "B").startswith("OK:")


def test_create_chart_invalid_type():
    with pytest.raises(ValueError):
        _call(tools.create_chart, 0, "scatter", "A", "B")


def test_create_chart_invalid_x_col():
    with pytest.raises(ValueError):
        _call(tools.create_chart, 0, "bar", "11", "B")


def test_create_chart_invalid_y_col():
    with pytest.raises(ValueError):
        _call(tools.create_chart, 0, "line", "A", "12")


def test_tools_list_includes_new():
    names = {t.name for t in tools.tools}
    for name in [
        "set_range",
        "clear_cells",
        "add_column",
        "delete_column",
        "format_cells",
        "set_formula",
        "get_sheet_data",
        "create_sheet",
        "activate_sheet",
        "rename_sheet",
        "duplicate_sheet",
        "delete_sheet",
    ]:
        assert name in names
