#!/usr/bin/env python3
"""
Excel 시트 생성 스크립트

기능:
- 커피 메뉴와 단가를 시트에 작성
- 수량 입력 칸 제공
- 금액(단가*수량) 자동 계산 수식 삽입
- 합계 행 제공 (수량/금액 합계)
- 기본 서식 적용 (머리글, 통화, 열 너비, 고정 창)

사용법:
  python generate_coffee_sheet.py --output /path/to/coffee_pricing.xlsx

필요 패키지:
  openpyxl
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from typing import List

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation


@dataclass(frozen=True)
class MenuItem:
    name: str
    unit_price_krw: int


def get_default_menu() -> List[MenuItem]:
    return [
        MenuItem("아메리카노", 4500),
        MenuItem("카페라떼", 5000),
        MenuItem("바닐라라떼", 5500),
        MenuItem("카푸치노", 5000),
        MenuItem("카라멜마키아토", 5800),
        MenuItem("콜드브루", 5000),
        MenuItem("에스프레소", 4000),
        MenuItem("카페모카", 5500),
        MenuItem("녹차라떼", 5500),
        MenuItem("핫초코", 5000),
    ]


def set_header_style(ws) -> None:
    header_fill = PatternFill(start_color="FFEFEFEF", end_color="FFEFEFEF", fill_type="solid")
    header_font = Font(bold=True)
    thin = Side(border_style="thin", color="FFBFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border


def set_table_borders(ws, start_row: int, end_row: int, start_col: int, end_col: int) -> None:
    thin = Side(border_style="thin", color="FFDDDDDD")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows(min_row=start_row, max_row=end_row, min_col=start_col, max_col=end_col):
        for cell in row:
            cell.border = border


def auto_width(ws) -> None:
    widths = {}
    for row in ws.rows:
        for cell in row:
            value = cell.value
            if value is None:
                length = 0
            else:
                text = str(value)
                length = len(text)
            col_letter = cell.column_letter
            widths[col_letter] = max(widths.get(col_letter, 0), length)

    for col_letter, length in widths.items():
        # 여유 폭 가산
        ws.column_dimensions[col_letter].width = min(40, length + 2)


def add_integer_validation(ws, data_range: str) -> None:
    # 0 이상의 정수만 허용
    dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    dv.error = "0 이상 정수만 입력하세요."
    dv.errorTitle = "잘못된 입력"
    dv.prompt = "수량을 입력하세요 (0 이상의 정수)"
    dv.promptTitle = "수량 입력"
    ws.add_data_validation(dv)
    dv.add(data_range)


def create_workbook(output_path: str) -> None:
    menu = get_default_menu()

    wb = Workbook()
    ws = wb.active
    ws.title = "커피 판매 시트"

    # 헤더
    headers = ["메뉴", "단가(원)", "수량", "금액(원)", "비고"]
    ws.append(headers)

    # 본문 데이터 및 수식
    first_data_row = 2
    for idx, item in enumerate(menu, start=first_data_row):
        ws.cell(row=idx, column=1, value=item.name)
        ws.cell(row=idx, column=2, value=item.unit_price_krw)
        ws.cell(row=idx, column=3, value=None)
        # 금액 = B(row) * C(row)
        ws.cell(row=idx, column=4, value=f"=B{idx}*C{idx}")
        ws.cell(row=idx, column=5, value=None)

    last_data_row = first_data_row + len(menu) - 1

    # 합계 행
    total_row = last_data_row + 1
    ws.cell(row=total_row, column=1, value="합계")
    ws.cell(row=total_row, column=2, value=None)
    ws.cell(row=total_row, column=3, value=f"=SUM(C{first_data_row}:C{last_data_row})")
    ws.cell(row=total_row, column=4, value=f"=SUM(D{first_data_row}:D{last_data_row})")
    ws.cell(row=total_row, column=5, value=None)

    # 서식: 통화, 정렬, 머리글, 테이블 테두리, 고정 창, 필터
    krw_format = "\u20A9#,##0"  # ₩#,##0
    for r in range(first_data_row, total_row + 1):
        ws.cell(row=r, column=2).number_format = krw_format
        ws.cell(row=r, column=4).number_format = krw_format

    set_header_style(ws)
    set_table_borders(ws, start_row=1, end_row=total_row, start_col=1, end_col=5)

    # 고정 창 (헤더 고정)
    ws.freeze_panes = "A2"

    # 필터
    ws.auto_filter.ref = f"A1:E{total_row}"

    # 수량 입력 유효성 검사
    add_integer_validation(ws, data_range=f"C{first_data_row}:C{last_data_row}")

    # 열 너비 자동 조정
    auto_width(ws)

    # 사용 설명 텍스트
    ws.cell(row=1, column=7, value="사용 방법")
    ws.cell(row=2, column=7, value="- C열 수량에 판매 잔수를 입력하세요.")
    ws.cell(row=3, column=7, value="- 금액은 자동 계산됩니다.")
    ws.cell(row=4, column=7, value="- 합계 행에서 총 수량과 총 금액을 확인하세요.")

    wb.save(output_path)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="커피 금액 산출 엑셀 시트 생성기")
    parser.add_argument(
        "--output",
        type=str,
        default="/workspace/coffee_pricing.xlsx",
        help="생성할 .xlsx 파일 경로 (기본: /workspace/coffee_pricing.xlsx)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    create_workbook(args.output)
    print(f"✅ 생성 완료: {args.output}")


if __name__ == "__main__":
    main()

