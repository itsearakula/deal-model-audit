from deal_model_audit.formulas import (
    errors_in_formula, find_refs, normalize_formula, numeric_literals, col_to_num, num_to_col)


def test_col_roundtrip():
    for n in (1, 26, 27, 52, 703, 16384):
        assert col_to_num(num_to_col(n)) == n


def test_simple_refs():
    refs = find_refs("=B5*(1+$C$3)+SUM(D1:F3)")
    got = [(r.r1, r.c1, r.r2, r.c2) for r in refs]
    assert got == [(5, 2, 5, 2), (3, 3, 3, 3), (1, 4, 3, 6)]


def test_sheet_refs_quoted_and_external():
    refs = find_refs("='Old BS'!E4+Assumptions!$C$3+[1]Comps!B4")
    assert refs[0].sheet == "Old BS"
    assert refs[1].sheet == "Assumptions"
    assert refs[2].external and refs[2].book == "[1]"


def test_whole_column_and_row_refs():
    refs = find_refs("=SUM(A:B)+SUM(3:4)")
    assert refs[0].c1 == 1 and refs[0].c2 == 2 and refs[0].r2 > 1000
    assert refs[1].r1 == 3 and refs[1].r2 == 4


def test_strings_are_ignored():
    assert find_refs('="A1 is text"&B2')[0].text == "B2"
    assert len(find_refs('="A1 is text"&B2')) == 1
    assert numeric_literals('="growth 1.07"&C3') == []


def test_function_names_not_refs():
    assert find_refs("=LOG10(B2)+ATAN2(C1,D1)") == find_refs("=LOG10(B2)+ATAN2(C1,D1)")
    assert [r.text for r in find_refs("=LOG10(B2)")] == ["B2"]


def test_errors_in_formula():
    assert errors_in_formula("=A1+#REF!") == ["#REF!"]
    assert errors_in_formula('="#REF!"&A1') == []
    assert errors_in_formula("=A1/B1") == []


def test_numeric_literals():
    lits = [x for x, _ in numeric_literals("=B5*1.05+C10/365-$D$3*2")]
    assert lits == ["1.05", "365", "2"]
    assert numeric_literals("=SUM(A1:A10)") == []


def test_normalize_row_copies_match():
    a = normalize_formula("=D3*(1+Assumptions!$C$3)", 3, 5)
    b = normalize_formula("=E3*(1+Assumptions!$C$3)", 3, 6)
    assert a == b
    c = normalize_formula("=G4*Assumptions!$C$5", 5, 7)
    d = normalize_formula("=G3*Assumptions!$C$5", 5, 7)
    assert c != d


def test_normalize_absolute_vs_relative():
    assert normalize_formula("=$B3", 3, 3) != normalize_formula("=B3", 3, 4)
