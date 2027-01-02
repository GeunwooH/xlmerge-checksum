import datetime
import os
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "tests" / "data"
EXAMPLES = ROOT / "examples"
sys.path.insert(0, str(ROOT))

import xlmerge  # noqa: E402


def cli(*args):
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    return subprocess.run([sys.executable, str(ROOT / "xlmerge.py"), *map(str, args)],
                          capture_output=True, text=True, encoding="utf-8", env=env)


def sheet_rows(path, name):
    return list(openpyxl.load_workbook(path)[name].iter_rows(values_only=True))


def sales(tmp_path):
    out = tmp_path / "sales.xlsx"
    rep = xlmerge.merge([DATA / "a-shop.csv", DATA / "b-pos-cp949.tsv", DATA / "c-store.xlsx"], out,
                        rules=DATA / "sales-rules.json")
    return out, rep


def test_sales_totals_match_hand_count(tmp_path):
    out, rep = sales(tmp_path)
    assert (rep["rows_in"], rep["duplicates"], rep["rows_out"], rep["needs_check"]) == (9, 1, 8, 2)
    assert rep["sums"]["금액"] == {"before": 62400, "duplicates": 12000, "after": 50400}
    assert rep["sums"]["수량"] == {"before": 108, "duplicates": 10, "after": 98}
    assert rep["check_ok"] == rep["check_total"] == 3

    check = sheet_rows(out, "검산")
    assert check[0][:6] == ("원본", "인코딩", "읽은 행", "중복 제거 행", "취합 행", "확인 필요 행")
    assert [r[:6] for r in check[1:5]] == [
        ("a-shop.csv", "utf-8", 4, 1, 3, 1),
        ("b-pos-cp949.tsv", "cp949", 3, 0, 3, 1),
        ("c-store.xlsx:12월", "xlsx", 2, 0, 2, 0),
        ("합계", None, 9, 1, 8, 2),
    ]
    assert check[1][6:] == (28, 10, 18, 31500, 12000, 19500)
    assert check[4][6:] == (108, 10, 98, 62400, 12000, 50400)
    assert ("매핑 안 된 열", "c-store.xlsx:12월", "비고") in [r[:3] for r in check]


def test_excel_unicode_text_with_utf8_csv(tmp_path):
    out = tmp_path / "sales.xlsx"
    rep = xlmerge.merge([DATA / "a-shop.csv", DATA / "d-unicode.txt"], out, rules=DATA / "sales-rules.json")
    assert (rep["rows_in"], rep["duplicates"], rep["rows_out"]) == (6, 1, 5)
    assert rep["sums"]["금액"]["after"] == 22500
    assert rep["check_ok"] == rep["check_total"] == 3
    assert sheet_rows(out, "검산")[2][:3] == ("d-unicode.txt", "utf-16", 2)
    assert sheet_rows(out, "취합")[-1][1:5] == ("한빛상사", "지우개", 1, 2000)


def test_utf16_big_endian_bom():
    text = "이름,금액\n가,1000\n"
    assert xlmerge.decode(b"\xfe\xff" + text.encode("utf-16-be"), "be.csv") == (text, "utf-16")


def test_merged_sheet_keeps_values_and_flags_problems(tmp_path):
    out, _ = sales(tmp_path)
    rows = sheet_rows(out, "취합")
    assert rows[0] == ("날짜", "거래처", "상품", "수량", "금액", "원본 파일", "원본 행", "확인 필요")
    body = {(r[5], r[6]): r for r in rows[1:]}
    assert body[("b-pos-cp949.tsv", 3)][1:5] == ("바사유통", "지우개", 50, -5000)
    assert body[("b-pos-cp949.tsv", 4)][7] == "날짜 빈 값"
    assert body[("a-shop.csv", 5)][7] == "금액 숫자 아님: 'abc'"
    assert body[("a-shop.csv", 4)][4] == 7500
    assert body[("c-store.xlsx:12월", 3)][0] == datetime.datetime(2025, 12, 19)


def test_duplicate_sheet_points_to_kept_row(tmp_path):
    out, _ = sales(tmp_path)
    dups = sheet_rows(out, "중복")
    assert dups[1:] == [(dups[1][0], "가나상사", "볼펜", 10, 12000, "a-shop.csv", 3, "a-shop.csv", 2)]


def test_public_example_cli(tmp_path):
    out = tmp_path / "pop.xlsx"
    run = cli(out, *sorted(EXAMPLES.glob("*.csv")), "--rules", EXAMPLES / "rules.json")
    assert run.returncode == 0, run.stderr
    assert "rows_in=19 duplicates=1 rows_out=18 needs_check=0 check_ok=2/2" in run.stdout
    check = sheet_rows(out, "검산")
    assert [r[:6] for r in check[1:4]] == [
        ("pop-2022.csv", "utf-8", 6, 0, 6, 0),
        ("pop-2023-cp949.csv", "cp949", 7, 1, 6, 0),
        ("pop-2024.csv", "utf-8", 6, 0, 6, 0),
    ]
    assert check[4][6:9] == (7733080628, 1410710000, 6322370628)
    merged = sheet_rows(out, "취합")
    kor = [r for r in merged if r[1] == "KOR"]
    assert [(r[0], r[2], r[3]) for r in kor] == [
        ("Korea, Rep.", "2022", 51672569), ("대한민국", "2023", 51712619), ("Korea, Rep.", "2024", 51751065)]
    assert sheet_rows(out, "요약_연도")[1:] == [("2022", 6, 2105827330), ("2023", 6, 2107333786), ("2024", 6, 2109209512)]


def test_public_example_english_labels(tmp_path):
    out = tmp_path / "pop-en.xlsx"
    run = cli(out, *sorted(EXAMPLES.glob("*.csv")), "--rules", EXAMPLES / "rules.json", "--lang", "en")
    assert run.returncode == 0, run.stderr
    assert "check_ok=2/2" in run.stdout
    assert "인구: Source 7,733,080,628 - Duplicates 1,410,710,000 = Merged 6,322,370,628" in run.stdout

    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Merged", "Checksum", "Duplicates", "Summary_연도"]
    assert next(wb["Merged"].values) == (
        "국가", "국가코드", "연도", "인구", "Source file", "Source row", "Needs check")
    assert next(wb["Duplicates"].values)[-2:] == ("Kept source file", "Kept source row")
    assert next(wb["Summary_연도"].values) == ("연도", "Count", "인구")
    check = list(wb["Checksum"].values)
    assert check[0] == ("Source", "Encoding", "Rows read", "Duplicates removed", "Rows kept",
                        "Rows to check", "인구 source total", "인구 duplicate total", "인구 merged total")
    assert check[4] == ("Total", None, 19, 1, 18, 0, 7733080628, 1410710000, 6322370628)
    assert [row[:4] for row in check if row[3] == "OK"] == [
        ("Row count", 18, 18, "OK"), ("인구 total", 6322370628, 6322370628, "OK")]


def test_english_labels_keep_flagged_values(tmp_path):
    out = tmp_path / "sales-en.xlsx"
    rep = xlmerge.merge([DATA / "a-shop.csv", DATA / "b-pos-cp949.tsv"], out,
                        rules=DATA / "sales-rules.json", lang="en")
    assert rep["needs_check"] == 2
    rows = sheet_rows(out, "Merged")
    assert [(row[4], row[-1]) for row in rows[1:] if row[-1]] == [
        ("abc", "금액 not a number: 'abc'"), (500, "날짜 missing value")]


def test_wildcard_aliases_map_month_columns(tmp_path):
    # Monthly public CSVs name the same column "2026년01월_계", "2026년02월_계", ...
    for month, total in (("01", "1,200"), ("02", "1,300")):
        (tmp_path / f"m{month}.csv").write_text(
            f'행정구역,2026년{month}월_남자,2026년{month}월_계\n서울,600,"{total}"\n', encoding="utf-8")
    out = tmp_path / "out.xlsx"
    rep = xlmerge.merge([tmp_path / "m01.csv", tmp_path / "m02.csv"], out,
                        rules={"columns": {"행정구역": [], "남자": ["*_남자"], "계": ["*_계"]}, "sum": ["계"]})
    assert rep["unmapped"] == {}
    assert sheet_rows(out, "취합")[1:] == [("서울", 600, 1200, "m01.csv", 2, None), ("서울", 600, 1300, "m02.csv", 2, None)]
    assert rep["check_ok"] == rep["check_total"]


def test_without_rules_columns_union_and_whole_row_dedupe(tmp_path):
    (tmp_path / "x.csv").write_text("코드,이름,금액\n001,가,1000\n002,나,2000\n", encoding="utf-8")
    (tmp_path / "y.csv").write_bytes("코드,금액,비고\n002,2000,\n001,1000,메모\n".encode("cp949"))
    out = tmp_path / "o.xlsx"
    rep = xlmerge.merge([tmp_path / "x.csv", tmp_path / "y.csv"], out)
    rows = sheet_rows(out, "취합")
    assert rows[0][:4] == ("코드", "이름", "금액", "비고")
    assert [r[:4] for r in rows[1:]] == [("001", "가", 1000, None), ("002", "나", 2000, None),
                                         ("002", None, 2000, None), ("001", None, 1000, "메모")]
    assert rep["duplicates"] == 0 and rep["sums"] == {"금액": {"before": 6000, "duplicates": 0, "after": 6000}}

    rep = xlmerge.merge([tmp_path / "x.csv", tmp_path / "y.csv"], out, dedupe_on=["코드"])
    assert (rep["duplicates"], rep["sums"]["금액"]["after"]) == (2, 3000)


def test_quoted_newline_and_decimal_sums(tmp_path):
    (tmp_path / "q.csv").write_text('id,memo,amt\nA,"two\nlines",0.1\nB,x,0.2\n', encoding="utf-8")
    rep = xlmerge.merge([tmp_path / "q.csv"], tmp_path / "q.xlsx")
    assert rep["sums"]["amt"]["after"] == 0.3
    assert [r[4] for r in sheet_rows(tmp_path / "q.xlsx", "취합")[1:]] == [2, 4]


def test_folder_input_skips_output_and_lock_files(tmp_path):
    (tmp_path / "a.csv").write_text("k,v\n1,10\n", encoding="utf-8")
    (tmp_path / "~$a.xlsx").write_bytes(b"lock")
    out = tmp_path / "merged.xlsx"
    rep = xlmerge.merge([tmp_path], out)
    rep2 = xlmerge.merge([tmp_path], out)
    assert rep["rows_in"] == rep2["rows_in"] == 1
    assert rep["skipped_files"] == [] and rep["check_ok"] == rep["check_total"]


def test_folder_with_xls_and_subfolder_fails_the_check(tmp_path):
    # A folder's .xls file and files in its subfolders are not read; the check must not say OK (#30).
    (tmp_path / "a.csv").write_text("k,v\n1,10\n", encoding="utf-8")
    (tmp_path / "old.xls").write_bytes(b"\xd0\xcf\x11\xe0")
    (tmp_path / "지점B").mkdir()
    (tmp_path / "지점B" / "b.csv").write_text("k,v\n2,20\n", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    r = cli(out, tmp_path)
    assert r.returncode == 1, r.stdout
    rows = [row[:4] for row in sheet_rows(out, "검산")]
    assert ("폴더에서 읽지 않은 파일 (하위 폴더, .xls 등)", 2, 0, "불일치") in rows
    assert [r[1] for r in rows if r[0] == "폴더에서 읽지 않은 파일 (하위 폴더, .xls 등)" and r[2] is None] == [
        "old.xls", str(Path("지점B") / "b.csv")]


@pytest.mark.parametrize("content, message", [
    (b"\xff\xfe\x00\x00broken", "인코딩"),
    (None, "파일이 없습니다"),
    (b"", "읽을 행이 없습니다"),
    ("역명,소변기수\n".encode("cp949"), "읽을 행이 없습니다"),
])
def test_bad_input_exits_2_with_message(tmp_path, content, message):
    src = tmp_path / "bad.csv"
    if content is not None:
        src.write_bytes(content)
    run = cli(tmp_path / "o.xlsx", src)
    assert run.returncode == 2
    assert message in run.stderr


@pytest.mark.parametrize("lang_args, message", [
    ((), "xlmerge: 오류: {}: 파일이 없습니다"),
    (("--lang", "en"), "xlmerge: error: {}: file not found"),
])
def test_missing_rules_exits_2_with_message(tmp_path, lang_args, message):
    out = tmp_path / "o.xlsx"
    rules = tmp_path / "missing.json"
    run = cli(out, DATA / "a-shop.csv", "--rules", rules, *lang_args)
    assert run.returncode == 2
    assert run.stderr.strip() == message.format(rules)
    assert not out.exists()


def test_english_header_only_error(tmp_path):
    src = tmp_path / "header.csv"
    src.write_text("a,b\n", encoding="utf-8")
    run = cli(tmp_path / "o.xlsx", src, "--lang", "en")
    assert run.returncode == 2
    assert "xlmerge: error: No rows to read" in run.stderr
    assert src.name in run.stderr


def test_file_without_rows_adds_no_columns(tmp_path):
    # Dropping a folder that also holds a one-line note must not add the note text as a column.
    (tmp_path / "1.csv").write_text("이름,금액\n가,1000\n", encoding="utf-8")
    (tmp_path / "memo.txt").write_text("그냥 메모입니다\n", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    xlmerge.merge([tmp_path / "1.csv", tmp_path / "memo.txt"], out)
    assert sheet_rows(out, "취합")[0][:3] == ("이름", "금액", "원본 파일")
    assert [r[0] for r in sheet_rows(out, "검산")[1:3]] == ["1.csv", "memo.txt"]


def test_lone_dash_keeps_number_column(tmp_path):
    # Public CSVs (e.g. data.go.kr subway toilets) write "none" as "  -  " inside count columns.
    src = tmp_path / "toilets.csv"
    src.write_bytes("역명,소변기수\n서울,5\n시청,  -  \n종각,1,200\n".replace("1,200", '"1,200"').encode("cp949"))
    out = tmp_path / "o.xlsx"
    rep = xlmerge.merge([src], out)
    assert rep["sums"]["소변기수"]["after"] == 1205
    rows = sheet_rows(out, "취합")
    assert [r[1] for r in rows[1:]] == [5, "-", 1200]
    assert rep["needs_check"] == 0


def test_total_row_is_flagged_for_review(tmp_path):
    # Monthly sheets often end with a 합계 row; stacking them would count those numbers twice.
    src = tmp_path / "branch.csv"
    src.write_text("지점,금액\n강남,1000\n역삼,2000\n합 계,3000\n", encoding="utf-8")
    rep = xlmerge.merge([src], tmp_path / "o.xlsx")
    assert rep["needs_check"] == 1
    notes = [r[-1] for r in sheet_rows(tmp_path / "o.xlsx", "취합")[1:]]
    assert notes[:2] == [None, None] and "합계 행" in str(notes[2])


def test_english_labels_cover_title_and_total_rows(tmp_path):
    src = tmp_path / "branch.csv"
    src.write_text("Monthly report\n\n지점,금액\n강남,1000\n합 계,1000\n", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    rep = xlmerge.merge([src], out, lang="en")
    assert rep["needs_check"] == 1
    assert sheet_rows(out, "Merged")[2][-1] == "Possible total row: '합 계' (merging would count it twice)"
    assert ("Title rows skipped", "branch.csv", "1") in [row[:3] for row in sheet_rows(out, "Checksum")]


def test_rules_reject_unknown_keys(tmp_path):
    (tmp_path / "r.json").write_text('{"colums": {}}', encoding="utf-8")
    with pytest.raises(xlmerge.InputError, match="colums"):
        xlmerge.merge([DATA / "a-shop.csv"], tmp_path / "o.xlsx", rules=tmp_path / "r.json")


@pytest.mark.parametrize("raw, expected", [
    ("12,000", 12000), ("(5000)", -5000), ("△1,200", -1200), ("7500원", 7500), ("1.5", 1.5),
    ("1,2,3", None), ("abc", None), ("-", None),
    ("１２３，４５６", 123456), ("△ 1,200 원", -1200), ("1 234", 1234), ("12 34", None),
    ("1,234 567", None), ("1,234)", None), ("(1,234", None),
])
def test_to_number(raw, expected):
    assert xlmerge.to_number(raw)[0] == expected


@pytest.mark.parametrize("kind", ["csv", "tsv", "xlsx"])
def test_title_before_header_keeps_data_and_checksums(tmp_path, kind):
    source = tmp_path / f"titled.{kind}"
    rows = [("Monthly report",), (), ("vendor", "item", "amount"),
            ("A", "pencil", 1000), ("B", "eraser", 2000)]
    if kind == "xlsx":
        wb = openpyxl.Workbook()
        for row in rows:
            wb.active.append(row)
        wb.save(source)
    else:
        sep = "\t" if kind == "tsv" else ","
        source.write_text("\n".join(sep.join(map(str, row)) for row in rows) + "\n", encoding="utf-8")

    out = tmp_path / "out.xlsx"
    report = xlmerge.merge([source], out)
    assert report["rows_in"] == report["rows_out"] == 2
    assert report["sums"]["amount"] == {"before": 3000, "duplicates": 0, "after": 3000}
    assert report["check_ok"] == report["check_total"] == 2
    combined = sheet_rows(out, "취합")
    assert combined[0][:3] == ("vendor", "item", "amount")
    assert [row[4] for row in combined[1:]] == [4, 5]
    name = f"{source.name}:Sheet" if kind == "xlsx" else source.name
    assert ("제목 줄 건너뜀", name, "1") in [row[:3] for row in sheet_rows(out, "검산")]


def test_cells_beyond_header_are_flagged(tmp_path):
    # An unquoted "1,234" splits into two cells; the 234 must not vanish silently.
    source = tmp_path / "split.csv"
    source.write_text("지점,금액\n서울,1,234\n부산,500\n", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    report = xlmerge.merge([source], out)
    assert report["needs_check"] == 1
    assert sheet_rows(out, "취합")[1][-1] == "머리글보다 칸이 많아 뒤 칸을 취합하지 못함: 234"


def test_repeated_header_with_different_value_is_flagged(tmp_path):
    source = tmp_path / "dup.csv"
    source.write_text("지점,금액,금액\n서울,100,200\n부산,300,300\n", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    report = xlmerge.merge([source], out)
    assert report["needs_check"] == 1
    assert sheet_rows(out, "취합")[1][-1] == "금액 열 이름이 겹쳐 다른 값을 취합하지 못함: '200'"


def test_unreadable_number_is_flagged_and_column_keeps_its_sum(tmp_path):
    source = tmp_path / "mixed.csv"
    source.write_text('지점,금액\n서울,1000\n부산,"1,234 567"\n대구,2000\n', encoding="utf-8")
    out = tmp_path / "o.xlsx"
    report = xlmerge.merge([source], out)
    assert report["sums"]["금액"] == {"before": 3000, "duplicates": 0, "after": 3000}
    assert [(r[1], r[-1]) for r in sheet_rows(out, "취합")[1:]] == [
        (1000, None), ("1,234 567", "금액 숫자 아님: '1,234 567'"), (2000, None)]


def test_merged_group_header_joins_second_header_row(tmp_path):
    source = tmp_path / "group.xlsx"
    wb = openpyxl.Workbook()
    for row in [("지점", "매출", None), (None, "1분기", "2분기"), ("서울", 100, 200), ("부산", 300, 400)]:
        wb.active.append(row)
    wb.active.merge_cells("A1:A2")
    wb.active.merge_cells("B1:C1")
    wb.save(source)
    out = tmp_path / "o.xlsx"
    report = xlmerge.merge([source], out)
    assert report["rows_in"] == 2
    assert report["sums"] == {"매출 1분기": {"before": 400, "duplicates": 0, "after": 400},
                              "매출 2분기": {"before": 600, "duplicates": 0, "after": 600}}
    assert sheet_rows(out, "취합")[0][:3] == ("지점", "매출 1분기", "매출 2분기")


@pytest.mark.parametrize("name, text, where, n", [
    ("na.csv", "거래처,금액\na,\"1,200\"\nb,N/A\nc,\"3,400\"\n", "금액 열 (숫자로 읽지 못해 글자로 둠)", 2),
    ("usd.csv", "거래처,금액\na,\"$1,200\"\nb,$560.50\n", "금액 열 (숫자로 읽지 못해 글자로 둠)", 2),
    ("minus.csv", "거래처,금액\na,\u2212500\nb,\"1,200-\"\n", "금액 열 (숫자로 읽지 못해 글자로 둠)", 2),
    ("title.csv", "보고서\n부서\n기간\n작성자\n승인\n단위 원\n거래처,금액\na,100\nb,200\n",
     "title.csv 머리글 밖 칸", 2),
    ("extra.csv", "거래처,금액\na,100,11\nb,200,22\n", "extra.csv 머리글 밖 칸", 2),
])
def test_numbers_left_out_of_totals_fail_the_check(tmp_path, name, text, where, n):
    # Every number in the input must reach a total, or the check must not say OK (#29, #31, #32).
    source = tmp_path / name
    source.write_text(text, encoding="utf-8")
    out = tmp_path / "o.xlsx"
    r = cli(out, source)
    assert r.returncode == 1, r.stdout
    assert ("합계로 확인할 수 없는 칸", n, 0, "불일치") in [row[:4] for row in sheet_rows(out, "검산")]
    assert ("합계로 확인할 수 없는 칸", where, n) in [row[:3] for row in sheet_rows(out, "검산")]


def test_unmapped_number_column_fails_the_check(tmp_path):
    (tmp_path / "a.csv").write_text("거래처,금액\na,1000\n", encoding="utf-8")
    (tmp_path / "b.csv").write_text("거래처,공급가액\nc,3000\nd,4000\n", encoding="utf-8")
    rules = {"columns": {"거래처": [], "금액": []}}
    report = xlmerge.merge([tmp_path / "a.csv", tmp_path / "b.csv"], tmp_path / "o.xlsx", rules=rules)
    assert report["dropped_numbers"] == {"b.csv 매핑 안 된 열 공급가액": 2}
    assert report["check_ok"] < report["check_total"]


def test_formula_without_saved_value_fails_the_check(tmp_path):
    source = tmp_path / "f.xlsx"
    wb = openpyxl.Workbook()
    for row in [("거래처", "금액"), ("a", 100), ("b", "=1000+200"), ("c", 300)]:
        wb.active.append(row)
    wb.save(source)  # openpyxl saves formulas without a cached result
    report = xlmerge.merge([source], tmp_path / "o.xlsx")
    assert report["dropped_numbers"] == {"f.xlsx:Sheet 저장된 계산값이 없는 수식 (엑셀에서 열어 저장하면 읽힘)": 1}
    assert report["check_ok"] < report["check_total"]


def test_percent_text_mixed_with_plain_numbers_fails_the_check(tmp_path):
    (tmp_path / "a.csv").write_text("지점,달성률\n서울,12%\n부산,35%\n", encoding="utf-8")
    source = tmp_path / "b.xlsx"
    wb = openpyxl.Workbook()
    for row in [("지점", "달성률"), ("대구", 0.5)]:
        wb.active.append(row)
    wb.active["B2"].number_format = "0%"
    wb.save(source)
    report = xlmerge.merge([tmp_path / "a.csv", source], tmp_path / "o.xlsx")
    assert report["dropped_numbers"] == {"달성률 열: '%' 글자와 % 없는 숫자가 섞여 합계의 단위가 다름": 2}
    assert report["check_ok"] < report["check_total"]
    assert report["needs_check"] == 2


def test_text_and_code_columns_are_not_reported_as_dropped_numbers(tmp_path):
    source = tmp_path / "t.csv"
    source.write_text("이름,우편번호,금액\n서울,01234,100\n부산,04567,200\n", encoding="utf-8")
    report = xlmerge.merge([source], tmp_path / "o.xlsx")
    assert report["dropped_numbers"] == {}
    assert report["check_ok"] == report["check_total"]


def test_ids_longer_than_15_digits_stay_distinct_text(tmp_path):
    # Excel keeps 15 significant digits: two 18-digit order IDs became the same number with check_ok 3/3 (#38).
    source = tmp_path / "long-id.csv"
    source.write_text("order_id,amount\n123456789012345678,60\n123456789012345679,40\n", encoding="utf-8")
    out = tmp_path / "o.xlsx"
    report = xlmerge.merge([source], out)
    ids = [r[0] for r in sheet_rows(out, xlmerge.LABELS["ko"]["merged"])[1:]]
    assert ids == ["123456789012345678", "123456789012345679"]
    assert report["sums"] == {"amount": {"before": 100, "duplicates": 0, "after": 100}}
    assert report["dropped_numbers"] == {}


def test_merged_header_over_two_columns_keeps_first_data_row(tmp_path):
    # '품목' merged over code+name is one header row; the row below is data, not a second header (#26).
    source = tmp_path / "m.xlsx"
    wb = openpyxl.Workbook()
    for row in [("품목", None, "금액"), ("P-1", "사과", 1000), ("P-2", "배", 2000)]:
        wb.active.append(row)
    wb.active.merge_cells("A1:B1")
    wb.save(source)
    report = xlmerge.merge([source], tmp_path / "o.xlsx")
    assert report["rows_in"] == 2
    assert report["sums"] == {"금액": {"before": 3000, "duplicates": 0, "after": 3000}}


def test_single_column_with_quoted_comma_stays_single_column(tmp_path):
    source = tmp_path / "single.csv"
    source.write_text('name\n"Smith, Jane"\n"Alex, Kim"\n', encoding="utf-8")
    out = tmp_path / "out.xlsx"
    report = xlmerge.merge([source], out)
    assert report["rows_out"] == 2
    assert [r[0] for r in sheet_rows(out, "취합")] == ["name", "Smith, Jane", "Alex, Kim"]
    assert not any(r[0] == "제목 줄 건너뜀" for r in sheet_rows(out, "검산"))
