"""Tests for the custom-style CSV import parser."""
import app.csv_import as csv_import


def test_utf8_comma_with_header():
    content = "name,age\nAda,36\nLinus,55\n".encode("utf-8")
    resp = csv_import.parse_csv(content, ",", "utf-8", True)
    assert resp.columns == ["name", "age"]
    assert resp.rows[0]["name"] == "Ada"
    assert resp.rows[0]["age"] == "36"
    assert resp.rows[1]["name"] == "Linus"
    assert len(resp.rows) == 2


def test_gbk_semicolon_without_header_generates_columns():
    content = "张三;25\n李四;30\n".encode("gbk")
    resp = csv_import.parse_csv(content, ";", "gbk", False)
    assert resp.columns == ["col_1", "col_2"]
    assert resp.rows[0]["col_1"] == "张三"
    assert resp.rows[0]["col_2"] == "25"


def test_tab_delimiter():
    content = "name\tage\nAda\t36\n".encode("utf-8")
    resp = csv_import.parse_csv(content, "\t", "utf-8", True)
    assert resp.columns == ["name", "age"]
    assert resp.rows[0]["age"] == "36"


def test_rows_get_distinct_ids():
    content = "name\nA\nB\nC\n".encode("utf-8")
    resp = csv_import.parse_csv(content, ",", "utf-8", True)
    ids = [r["id"] for r in resp.rows]
    assert ids == ["1", "2", "3"]
    assert len(set(ids)) == 3


def test_ragged_rows_do_not_crash():
    content = "a,b,c\n1,2\n3,4,5,6\n".encode("utf-8")
    resp = csv_import.parse_csv(content, ",", "utf-8", True)
    assert resp.columns == ["a", "b", "c"]
    assert resp.rows[0].get("c") == ""
    assert resp.rows[1]["c"] == "5"


def test_detect_encoding_utf8():
    assert csv_import.detect_encoding("hello".encode("utf-8")) == "utf-8"
