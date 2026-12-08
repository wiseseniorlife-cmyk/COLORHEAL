#!/usr/bin/env python3
"""카페24 + 오늘의집 주문 파일을 합쳐 공급사용 발주서(xlsx)를 만듭니다.

사용 예:
    python3 baljoo/make_baljoo.py --cafe24 카페24주문.xlsx --ohou 오늘의집주문.xlsx
    python3 baljoo/make_baljoo.py --cafe24 카페24주문.csv            # 오늘의집 없이

기본 양식은 CJ대한통운 일괄접수 엑셀입니다(--format 기본 으로 예전 양식).
오늘의집 파일이 없거나 발송 전 주문이 0건이면 카페24 줄만 들어갑니다.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

HERE = Path(__file__).resolve().parent
DEFAULT_CONFIG = HERE / "columns.json"
DEFAULT_SENDER = HERE / "sender.json"
INTERNAL_FIELDS = ["판매처", "주문번호", "주문일", "상품명", "옵션", "수량", "수령인", "연락처", "우편번호", "주소", "배송메시지"]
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


def to_lines(channel: str, rows: list[dict], conf: dict) -> list[dict]:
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
        line = {c: "" for c in INTERNAL_FIELDS}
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


_PLACEHOLDER = re.compile(r"\{([^{}]+)\}")


def render(lines: list[dict], fmt: dict, sender: dict) -> tuple[list[str], list[list]]:
    """양식(formats.X.columns)에 맞춰 발주서 행을 만듭니다."""
    cols = list(fmt["columns"].keys())
    out = []
    for line in lines:
        def val(m):
            key = m.group(1)
            if key.startswith("보내는분."):
                return str(sender.get(key.split(".", 1)[1], ""))
            return str(line.get(key, ""))
        row = []
        for tmpl in fmt["columns"].values():
            if tmpl == "{수량}":
                row.append(line.get("수량", ""))  # 숫자 그대로
            else:
                row.append(" ".join(_PLACEHOLDER.sub(val, tmpl).split()))
        out.append(row)
    return cols, out


def load_sender(path: Path | None) -> dict:
    path = Path(path) if path else DEFAULT_SENDER
    if path.exists():
        return {k: v for k, v in json.loads(path.read_text(encoding="utf-8")).items() if not k.startswith("_")}
    return {}


def write_xlsx(cols: list[str], rows: list[list], path: Path, title: str = "발주서") -> None:
    out_cols = cols
    wb = Workbook()
    ws = wb.active
    ws.title = title
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.append(out_cols)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
    widths = {"판매처": 10, "주문번호": 22, "주문일": 17, "상품명": 36, "옵션": 24, "수량": 6,
              "수령인": 10, "연락처": 15, "우편번호": 9, "주소": 48, "배송메시지": 28,
              "고객주문번호": 22, "받는분성명": 10, "받는분전화번호": 15, "받는분기타연락처": 15,
              "받는분우편번호": 9, "받는분주소": 48, "품목명": 40, "내품수량": 8, "배송메세지": 28,
              "보내는분성명": 10, "보내는분전화번호": 15, "보내는분주소": 40}
    for i, col in enumerate(out_cols, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = widths.get(col, 14)
    ws.freeze_panes = "A2"
    wb.save(path)


# ---------- 실행 ----------
def build(cafe24: Path | None, ohou: Path | None, config: Path = DEFAULT_CONFIG):
    cfg = json.loads(Path(config).read_text(encoding="utf-8"))
    lines, counts = [], {}
    for channel, path in (("카페24", cafe24), ("오늘의집", ohou)):
        if not path:
            counts[channel] = 0
            continue
        ch_lines = to_lines(channel, read_table(path), cfg["channels"][channel])
        counts[channel] = len(ch_lines)
        lines.extend(ch_lines)
    return lines, cfg, counts


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="카페24 + 오늘의집 주문을 합쳐 발주서 xlsx를 만듭니다.")
    ap.add_argument("--cafe24", type=Path, help="카페24 주문 내보내기 파일(xlsx/csv)")
    ap.add_argument("--ohou", type=Path, help="오늘의집 주문 내보내기 파일(xlsx/csv), 없으면 생략")
    ap.add_argument("--out-dir", type=Path, default=DEFAULT_OUT_DIR, help=f"저장 폴더 (기본 {DEFAULT_OUT_DIR})")
    ap.add_argument("--out", type=Path, help="저장할 파일 경로를 직접 지정")
    ap.add_argument("--label", default="카페24+오늘의집", help="파일 이름 꼬리표 (기본 카페24+오늘의집)")
    ap.add_argument("--config", type=Path, default=DEFAULT_CONFIG, help="열 이름 설정 파일")
    ap.add_argument("--format", dest="fmt", help="발주서 양식 이름 (기본: columns.json 의 default_format, 지금은 CJ)")
    ap.add_argument("--sender", type=Path, help=f"보내는분 정보 파일 (기본 {DEFAULT_SENDER})")
    args = ap.parse_args(argv)
    if not args.cafe24 and not args.ohou:
        ap.error("--cafe24 또는 --ohou 중 하나는 있어야 합니다.")

    lines, cfg, counts = build(args.cafe24, args.ohou, args.config)
    fmt_name = args.fmt or cfg.get("default_format", "기본")
    if fmt_name not in cfg["formats"]:
        ap.error(f"양식 '{fmt_name}' 이 없습니다. 가능한 값: {list(cfg['formats'])}")
    fmt = cfg["formats"][fmt_name]
    sender = load_sender(args.sender)
    if "{보내는분." in json.dumps(fmt, ensure_ascii=False) and not sender:
        print("주의: sender.json 이 없어 보내는분 칸이 비어 있습니다. baljoo/sender.example.json 을 복사해 채우세요.")
    if not lines:
        print("발주할 주문이 0건이라 파일을 만들지 않았습니다.")
        return 1
    out = args.out or next_output_path(args.out_dir, dt.date.today(), args.label)
    cols, rows = render(lines, fmt, sender)
    write_xlsx(cols, rows, out, fmt.get("sheet_title", "발주서"))
    print(f"[{fmt_name} 양식] 카페24 {counts['카페24']}줄, 오늘의집 {counts['오늘의집']}줄 → {out}")
    if counts["오늘의집"] == 0:
        print("(오늘의집 발송 전 주문 0건: 카페24 줄만 넣었습니다)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
