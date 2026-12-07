import csv
import datetime as dt
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "baljoo"))
import make_baljoo as mb  # noqa: E402


def _xlsx(path, header, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(header)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


CAFE24_HEADER = ["주문번호", "주문일시", "상품명", "상품옵션", "수량", "수령인",
                 "수령인 휴대전화", "수령인 우편번호", "수령인 주소(전체)", "배송메시지"]
OHOU_HEADER = ["주문번호", "주문일시", "상품명", "옵션명", "수량", "수취인명",
               "수취인 연락처", "우편번호", "배송지 주소", "배송메모", "배송상태"]


def test_merge_both_channels_and_filter_status(tmp_path):
    c = _xlsx(tmp_path / "c.xlsx", CAFE24_HEADER, [
        ["20261207-0001", dt.datetime(2026, 12, 7, 9, 30), "컬러힐 A", "색상=블루", 2,
         "홍길동", "010-0000-0000", "12345", "서울시 어딘가 1", "문앞"],
    ])
    o = _xlsx(tmp_path / "o.xlsx", OHOU_HEADER, [
        ["O-1", "2026-12-07", "컬러힐 B", "그린", 1, "김철수", "010-1111-1111", "54321", "부산시 2", "", "발송 전"],
        ["O-2", "2026-12-07", "컬러힐 C", "", 1, "이영희", "010-2222-2222", "11111", "대구시 3", "", "배송완료"],
    ])
    lines, cols, counts = mb.build(c, o)
    assert counts == {"카페24": 1, "오늘의집": 1}
    assert [l["판매처"] for l in lines] == ["카페24", "오늘의집"]
    assert lines[0]["수량"] == 2 and lines[0]["주문일"] == "2026-12-07 09:30"
    assert lines[1]["수령인"] == "김철수"


def test_ohou_zero_rows_gives_cafe24_only(tmp_path):
    c = tmp_path / "c.csv"
    with c.open("w", newline="", encoding="cp949") as f:
        w = csv.writer(f)
        w.writerow(CAFE24_HEADER)
        w.writerow(["1", "2026-12-07", "컬러힐 A", "", "3", "홍길동", "010", "1", "주소", ""])
    o = _xlsx(tmp_path / "o.xlsx", OHOU_HEADER, [])
    lines, _, counts = mb.build(c, o)
    assert counts == {"카페24": 1, "오늘의집": 0}
    assert len(lines) == 1 and lines[0]["수량"] == 3


def test_missing_required_column_is_explained(tmp_path):
    c = _xlsx(tmp_path / "c.xlsx", ["주문번호", "뭔가"], [["1", "x"]])
    try:
        mb.build(c, None)
    except ValueError as e:
        assert "columns.json" in str(e)
    else:
        raise AssertionError("ValueError expected")


def test_cli_writes_file_with_sequence(tmp_path):
    c = _xlsx(tmp_path / "c.xlsx", CAFE24_HEADER, [
        ["1", "2026-12-07", "컬러힐 A", "", 1, "홍길동", "010", "1", "주소", ""],
    ])
    out_dir = tmp_path / "out"
    assert mb.main(["--cafe24", str(c), "--out-dir", str(out_dir)]) == 0
    assert mb.main(["--cafe24", str(c), "--out-dir", str(out_dir)]) == 0
    names = sorted(p.name for p in out_dir.iterdir())
    mmdd = dt.date.today().strftime("%m%d")
    assert names == [f"{mmdd}-1_초안_카페24+오늘의집.xlsx", f"{mmdd}-2_초안_카페24+오늘의집.xlsx"]
    ws = load_workbook(out_dir / names[0]).active
    assert ws["A1"].value == "판매처" and ws["A2"].value == "카페24"
