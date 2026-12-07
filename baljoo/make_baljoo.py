#!/usr/bin/env python3
"""카페24 + 오늘의집 주문 파일을 합쳐 공급사용 발주서(xlsx)를 만듭니다.

사용 예:
    python3 baljoo/make_baljoo.py --cafe24 카페24주문.xlsx --ohou 오늘의집주문.xlsx
    python3 baljoo/make_baljoo.py --cafe24 카페24주문.csv            # 오늘의집 없이

오늘의집 파일이 없거나 발송 전 주문이 0건이면 카페24 줄만 들어갑니다.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
DEFAULT_CONFIG = HERE / "columns.json"
DEFAULT_OUT_DIR = Path.home() / "컬러힐_발주작업" / "만든파일"


# ---------- 읽기 ----------
def _norm(s) -> str:
    return "".join(str(s).split()) if s is not None else ""


def read_table(path: Path) -> list[dict]:
    """xlsx/csv 첫 시트를 읽어 [{헤더: 값}] 목록으로 돌려줍니다."""
    path = Path(path)
    if path.suffix.lower() == ".csv":
        for enc in ("utf-8-sig", "cp949"):
            try:
                with path.open(newline="", encoding=enc) as f:
                    rows = list(csv.reader(f))
                break
            except UnicodeDecodeError:
                continue
        else:
            raise ValueError(f"CSV 인코딩을 읽지 못했습니다: {path}")
    else:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    if not rows:
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    return [dict(zip(header, r)) for r in rows[1:]]


def _pick(row: dict, candidates, normalized: dict):
    for c in candidates or []:
        key = normalized.get(_norm(c))
        if key is not None:
            return row.get(key)
    return None


def _clean(v):
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def to_lines(channel: str, rows: list[dict], conf: dict, out_cols: list[str]) -> list[dict]:
    fields = conf["fields"]
    lines = []
    if not rows:
        return lines
    normalized = {_norm(k): k for k in rows[0].keys()}
    missing = [f for f in ("상품명", "수량") if not any(_norm(c) in normalized for c in fields.get(f, []))]
    if missing:
        raise ValueError(
            f"[{channel}] 필수 열을 찾지 못했습니다: {missing}. 파일 헤더: {list(rows[0].keys())}\n"
            f"baljoo/columns.json 의 '{channel}' 항목에 실제 헤더 이름을 추가하세요."
        )
    statuses = {_norm(s) for s in conf.get("include_statuses") or []}
    for row in rows:
        if conf.get("status_column") and statuses:
            st = _norm(_pick(row, conf["status_column"], normalized))
            if st and st not in statuses:
                continue
        line = {c: "" for c in out_cols}
        line["판매처"] = channel
        for f, cands in fields.items():
            line[f] = _clean(_pick(row, cands, normalized))
        if not line["상품명"]:
            continue
        try:
            line["수량"] = int(float(line["수량"] or 0))
        except ValueError:
            pass
        lines.append(line)
    return lines


# ---------- 쓰기 ----------
def next_output_path(out_dir: Path, today: dt.date, label: str) -> Path:
    """MMDD-N_초안_<label>.xlsx, 같은 날 파일이 있으면 N을 올립니다."""
    out_dir.mkdir(parents=True, exist_ok=True)
    mmdd = today.strftime("%m%d")
    n = 1
    while True:
        p = out_dir / f"{mmdd}-{n}_초안_{label}.xlsx"
        if not p.exists():
            return p
        n += 1


def write_xlsx(lines: list[dict], out_cols: list[str], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "발주서"
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.append(out_cols)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    for line in lines:
        ws.append([line.get(c, "") for c in out_cols])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
    widths = {"판매처": 10, "주문번호": 22, "주문일": 17, "상품명": 36, "옵션": 24, "수량": 6,
              "수령인": 10, "연락처": 15, "우편번호": 9, "주소": 48, "배송메시지": 28}
    for i, col in enumerate(out_cols, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = widths.get(col, 14)
    ws.freeze_panes = "A2"
    wb.save(path)


# ---------- 실행 ----------
def build(cafe24: Path | None, ohou: Path | None, config: Path = DEFAULT_CONFIG):
    cfg = json.loads(Path(config).read_text(encoding="utf-8"))
    out_cols = cfg["output_columns"]
    lines, counts = [], {}
    for channel, path in (("카페24", cafe24), ("오늘의집", ohou)):
        if not path:
            counts[channel] = 0
            continue
        ch_lines = to_lines(channel, read_table(path), cfg["channels"][channel], out_cols)
        counts[channel] = len(ch_lines)
        lines.extend(ch_lines)
    return lines, out_cols, counts


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="카페24 + 오늘의집 주문을 합쳐 발주서 xlsx를 만듭니다.")
    ap.add_argument("--cafe24", type=Path, help="카페24 주문 내보내기 파일(xlsx/csv)")
    ap.add_argument("--ohou", type=Path, help="오늘의집 주문 내보내기 파일(xlsx/csv), 없으면 생략")
    ap.add_argument("--out-dir", type=Path, default=DEFAULT_OUT_DIR, help=f"저장 폴더 (기본 {DEFAULT_OUT_DIR})")
    ap.add_argument("--out", type=Path, help="저장할 파일 경로를 직접 지정")
    ap.add_argument("--label", default="카페24+오늘의집", help="파일 이름 꼬리표 (기본 카페24+오늘의집)")
    ap.add_argument("--config", type=Path, default=DEFAULT_CONFIG, help="열 이름 설정 파일")
    args = ap.parse_args(argv)
    if not args.cafe24 and not args.ohou:
        ap.error("--cafe24 또는 --ohou 중 하나는 있어야 합니다.")

    lines, out_cols, counts = build(args.cafe24, args.ohou, args.config)
    if not lines:
        print("발주할 주문이 0건이라 파일을 만들지 않았습니다.")
        return 1
    out = args.out or next_output_path(args.out_dir, dt.date.today(), args.label)
    write_xlsx(lines, out_cols, out)
    print(f"카페24 {counts['카페24']}줄, 오늘의집 {counts['오늘의집']}줄 → {out}")
    if counts["오늘의집"] == 0:
        print("(오늘의집 발송 전 주문 0건: 카페24 줄만 넣었습니다)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
