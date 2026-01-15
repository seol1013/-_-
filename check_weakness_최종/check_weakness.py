#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import datetime
import re
import subprocess
import csv
import stat
import pwd
import grp
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------
# 엑셀로 뽑는 코드 모음(현재는 28 ~41만 뽑음
# ---------------------------------------------------------
# U-28 ~ U-41 결과만 모아두는 리스트
u28_41_results = []

def parse_code_name_from_title(title: str):
    """
    예) "[U-35] 웹서비스 디렉토리 리스팅 제거"
      -> code: "U-35", name: "웹서비스 디렉토리 리스팅 제거"
    """
    m = re.match(r'\[(U-\d+)\]\s*(.+)', title)
    if not m:
        return "", title
    return m.group(1), m.group(2).strip()

def add_result_from_title(title, overall_status, content_lines, level: str = ""):
    """
    모든 U-XX 점검 함수에서 최종 판단이 끝난 뒤 호출해서
    엑셀로 내보낼 데이터를 reports 리스트에 모아두는 헬퍼 함수.

    - title          : "[U-28] NIS, NIS+ 점검" 이런 형식
    - overall_status : "양호", "취약", "양호(해당 없음)", "참고(수동 점검 필요)" 등 최종 판단 문자열
    - content_lines  : 리포트 본문 (list[str]) - join해서 한 셀에 넣어줌
    - level          : 위험도(상/중/하 등) 필요하면 나중에 채울 수 있게 기본 ""로 둠
    """
    code, name = parse_code_name_from_title(title)
    content_full = "\n".join(content_lines) if isinstance(content_lines, list) else str(content_lines)

    # 레거시 호환성을 위한 u28_41_results
    u28_41_results.append({
        "code": code,
        "name": name,
        "level": level,
        "final": overall_status,
        "content": content_full,
    })
    
    # 통합 reports 리스트에 추가 (Excel 출력 및 상세 시트용)
    reports.append({
        "code": code,                                    # "U-01", "U-28" 등
        "title": name,                                   # "root 계정 SSH 원격 접속 제한" 등
        "result": overall_status,                        # "양호", "취약" 등
        "current_status_full": content_full,             # 전체 내용 (상세 시트용)
        "current_status": content_full,                  # 전체 내용 (호환성)
        "check_content": "",                             # 추후 확장 가능
        "purpose": "",
        "risk": "",
        "criteria": "",
        "action": "",
    })

def export_u28_41_to_excel(output_path: str):
    """
    u28_41_results 리스트에 모아둔 U-28 ~ U-41 점검 결과를
    엑셀 파일(xlsx)로 저장한다.

    - output_path : 저장할 파일 경로 (예: "/tmp/u28_41_result.xlsx")

    ※ openpyxl 필요:
        pip install openpyxl
    """
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "U-28~U-41"
    # Use a robust unified export modeled after the reference layout.
    from openpyxl.styles import Border, Side
    from openpyxl.worksheet.pagebreak import Break

    def setup_detail_sheet_layout(ws):
        # set column widths A~J
        for col in range(1, 11):
            col_letter = get_column_letter(col)
            ws.column_dimensions[col_letter].width = 18
        ws.default_row_height = 18
        ws.sheet_view.zoomScale = 80
        ws.page_setup.orientation = "portrait"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    def add_vuln_block(ws, start_row, code, name, status, body):
        line_count = body.count("\n") + 1
        body_height = max(6, line_count + 3)
        title_row = start_row
        status_row = start_row + 1
        body_start = start_row + 3
        body_end = body_start + body_height - 1

        thin = Side(border_style="thin", color="000000")
        thick = Side(border_style="medium", color="000000")

        ws.merge_cells(start_row=title_row, start_column=1, end_row=title_row, end_column=10)
        title_cell = ws.cell(row=title_row, column=1)
        title_cell.value = f"[{code}] {name}"
        title_cell.font = Font(size=14, bold=True)
        title_cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(start_row=status_row, start_column=1, end_row=status_row, end_column=10)
        status_cell = ws.cell(row=status_row, column=1)
        status_cell.value = f"판단: {status}"
        status_cell.font = Font(size=11, bold=True)
        status_cell.alignment = Alignment(horizontal="left", vertical="center")

        ws.merge_cells(start_row=body_start, start_column=1, end_row=body_end, end_column=10)
        body_cell = ws.cell(row=body_start, column=1)
        body_cell.value = body
        body_cell.font = Font(size=11)
        body_cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

        # apply thin border to block
        for r in range(title_row, body_end + 1):
            for c in range(1, 11):
                cell = ws.cell(row=r, column=c)
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # stronger outline
        for c in range(1, 11):
            ws.cell(row=title_row, column=c).border = Border(top=thick,
                                                              left=ws.cell(row=title_row, column=c).border.left,
                                                              right=ws.cell(row=title_row, column=c).border.right,
                                                              bottom=ws.cell(row=title_row, column=c).border.bottom)
            ws.cell(row=body_end, column=c).border = Border(bottom=thick,
                                                            left=ws.cell(row=body_end, column=c).border.left,
                                                            right=ws.cell(row=body_end, column=c).border.right,
                                                            top=ws.cell(row=body_end, column=c).border.top)
        for r in range(title_row, body_end + 1):
            ws.cell(row=r, column=1).border = Border(left=thick,
                                                     top=ws.cell(row=r, column=1).border.top,
                                                     right=ws.cell(row=r, column=1).border.right,
                                                     bottom=ws.cell(row=r, column=1).border.bottom)
            ws.cell(row=r, column=10).border = Border(right=thick,
                                                      top=ws.cell(row=r, column=10).border.top,
                                                      left=ws.cell(row=r, column=10).border.left,
                                                      bottom=ws.cell(row=r, column=10).border.bottom)

        return body_end + 2

    # build a combined workbook grouped by type (single summary + single detail)
    wb2 = Workbook()
    ws_sum = wb2.active
    ws_sum.title = "전체점검_요약"
    ws_sum.append(["점검번호", "점검 사항", "판단"])

    # collect codes in numeric order for predictable output
    def code_key(r):
        code = r.get("code", "")
        if not code.startswith("U-"):
            return 9999
        try:
            return int(code.split("-")[1])
        except:
            return 9999

    for r in sorted(reports, key=code_key):
        code = r.get("code", "")
        if not code.startswith("U-"):
            continue
        # 모든 U-XX 항목을 요약 시트에 추가
        ws_sum.append([code, r.get("title", ""), r.get("result", "")])

    ws_sum.column_dimensions["A"].width = 10
    ws_sum.column_dimensions["B"].width = 60
    ws_sum.column_dimensions["C"].width = 12
    for cell in ws_sum[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # single detail sheet: include only items judged '취약' (모든 U-XX 항목)
    ws_detail = wb2.create_sheet("전체점검_취약상세")
    setup_detail_sheet_layout(ws_detail)
    cur = 1
    for r in sorted(reports, key=code_key):
        code = r.get("code", "")
        if not code.startswith("U-"):
            continue
        # 모든 U-XX 항목 중 취약한 것만 상세 시트에 추가
        if r.get("result") == "취약":
            cur = add_vuln_block(ws_detail, cur, code, r.get("title", ""), r.get("result", ""), r.get("current_status_full", r.get("current_status", "")))

    wb2.save(output_path)


def export_u28_57_to_excel(output_path: str):
    """Compatibility wrapper: call the existing U-28~U-41 exporter which now
    produces the consolidated Detail sheet and Index. This ensures older
    calls to export_u28_57_to_excel succeed.
    """
    return export_u28_41_to_excel(output_path)

# -----------------------------------------------
# 엑셀 상세(구조화) 출력용 공용 스타일 / 헬퍼
# -----------------------------------------------
THIN_BORDER = Side(style="thin", color="000000")
MED_BORDER = Side(style="medium", color="000000")
HEADER_FILL = PatternFill(fill_type="solid", fgColor="DDDDDD")

def _code_sort_key(report):
    """
    'U-01', 'U-28' 이런 코드를 숫자로 정렬하기 위한 키 함수
    """
    code = report.get("code", "")
    if not code.startswith("U-"):
        return 9999
    try:
        return int(code.split("-")[1])
    except Exception:
        return 9999


def _extract_section(text: str, section_name: str) -> str:
    """
    리포트 전체 본문에서 <section_name> ~ 다음 섹션/최종판단 직전까지 부분만 잘라서 반환.
    예: section_name = '판단근거'
    """
    if not text:
        return ""

    lines = text.splitlines()
    start = None
    buf = []

    for i, line in enumerate(lines):
        s = line.strip()

        if start is None:
            if s.startswith(f"<{section_name}>"):
                start = i + 1  # 다음 줄부터 수집
            continue

        # 다른 섹션 시작(<...>)이나 [최종 판단] 만나면 종료
        if s.startswith("<") and not s.startswith(f"<{section_name}>"):
            break
        if s.startswith("[최종 판단]"):
            break

        buf.append(line)

    return "\n".join(buf).strip()


def _write_structured_block(ws, start_row: int, report: dict, desc_map: dict) -> int:
    """
    한 개의 U-XX 항목을
    - 점검사항(점검내용/점검목적/보안위협)
    - 판단기준(양호/취약)
    - 판단근거
    - [최종 판단]
    구조로 작성하고,
    마지막으로 사용한 다음 행 번호를 반환.
    """
    code = report.get("code", "")
    title = report.get("title", "")
    result = report.get("result", "")

    d = desc_map.get(code, {})
    check_content = d.get("check_content", "")
    purpose = d.get("purpose", "")
    risk = d.get("risk", "")
    criteria = d.get("criteria", "")

    full_text = report.get("current_status_full", report.get("current_status", ""))
    판단근거_text = _extract_section(full_text, "판단근거") or full_text

    # 판단기준 텍스트(양호/취약)
    good_criteria = criteria or "조직 보안 기준에 적합한 설정인 경우"
    bad_criteria = "위 양호 기준을 만족하지 못하는 모든 경우"

    # 스타일 공통
    thin = Side(border_style="thin", color="000000")
    thick = Side(border_style="medium", color="000000")
    header_fill = PatternFill("solid", fgColor="DDDDDD")

    def set_border_range(r1, c1, r2, c2, outer_thick=False):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = Border(
                    left=thin, right=thin, top=thin, bottom=thin
                )

        if outer_thick:
            # 상단/하단
            for c in range(c1, c2 + 1):
                cell_top = ws.cell(row=r1, column=c)
                cell_bottom = ws.cell(row=r2, column=c)
                cell_top.border = Border(
                    left=cell_top.border.left,
                    right=cell_top.border.right,
                    top=thick,
                    bottom=cell_top.border.bottom,
                )
                cell_bottom.border = Border(
                    left=cell_bottom.border.left,
                    right=cell_bottom.border.right,
                    top=cell_bottom.border.top,
                    bottom=thick,
                )
            # 좌/우
            for r in range(r1, r2 + 1):
                cell_left = ws.cell(row=r, column=c1)
                cell_right = ws.cell(row=r, column=c2)
                cell_left.border = Border(
                    left=thick,
                    right=cell_left.border.right,
                    top=cell_left.border.top,
                    bottom=cell_left.border.bottom,
                )
                cell_right.border = Border(
                    left=cell_right.border.left,
                    right=thick,
                    top=cell_right.border.top,
                    bottom=cell_right.border.bottom,
                )

    row = start_row

    # 0) 제목 행
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    title_cell = ws.cell(row=row, column=1)
    title_cell.value = f"[{code}] {title}"
    title_cell.font = Font(size=14, bold=True)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    row += 1

    # 1) 점검사항 블록 (3행)
    section_start = row
    fields = [
        ("점검내용", check_content),
        ("점검목적", purpose),
        ("보안위협", risk),
    ]
    # 왼쪽 '점검사항' (3행 병합)
    ws.merge_cells(start_row=row, start_column=1, end_row=row + 2, end_column=1)
    header_cell = ws.cell(row=row, column=1)
    header_cell.value = "점검사항"
    header_cell.font = Font(bold=True)
    header_cell.fill = header_fill
    header_cell.alignment = Alignment(horizontal="center", vertical="center")

    for i, (label, text) in enumerate(fields):
        r = row + i
        # 중간 라벨(점검내용/점검목적/보안위협)
        c_label = ws.cell(row=r, column=2)
        c_label.value = label
        c_label.font = Font(bold=True, size=10)
        c_label.fill = header_fill
        c_label.alignment = Alignment(horizontal="center", vertical="center")

        # 내용 셀 (C~J 병합)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=10)
        c_val = ws.cell(row=r, column=3)
        c_val.value = text
        c_val.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    row = section_start + 3  # 3행 사용

    # 2) 판단기준 블록 (양호/취약 2행)
    criteria_start = row
    # 왼쪽 '판단기준' (2행 병합)
    ws.merge_cells(start_row=row, start_column=1, end_row=row + 1, end_column=1)
    crit_header = ws.cell(row=row, column=1)
    crit_header.value = "판단기준"
    crit_header.font = Font(bold=True)
    crit_header.fill = header_fill
    crit_header.alignment = Alignment(horizontal="center", vertical="center")

    crit_rows = [
        ("양호", good_criteria),
        ("취약", bad_criteria),
    ]
    for i, (label, text) in enumerate(crit_rows):
        r = criteria_start + i
        c_label = ws.cell(row=r, column=2)
        c_label.value = label
        c_label.font = Font(bold=True, size=10)
        c_label.fill = header_fill
        c_label.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=10)
        c_val = ws.cell(row=r, column=3)
        c_val.value = text
        c_val.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    row = criteria_start + 2  # 2행 사용

    # 3) 판단근거 블록
    reason_start = row
    # 판단근거 내용 줄 수에 따라 세로 크기 조금 여유있게
    line_count = 판단근거_text.count("\n") + 1 if 판단근거_text else 1
    body_rows = max(5, line_count)  # 최소 5행 정도 확보

    # 왼쪽 '판단근거' 병합
    ws.merge_cells(start_row=reason_start, start_column=1,
                   end_row=reason_start + body_rows - 1, end_column=1)
    reason_header = ws.cell(row=reason_start, column=1)
    reason_header.value = "판단근거"
    reason_header.font = Font(bold=True)
    reason_header.fill = header_fill
    reason_header.alignment = Alignment(horizontal="center", vertical="top")

    # 오른쪽 전체 병합
    ws.merge_cells(start_row=reason_start, start_column=2,
                   end_row=reason_start + body_rows - 1, end_column=10)
    reason_cell = ws.cell(row=reason_start, column=2)
    reason_cell.value = 판단근거_text
    reason_cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    row = reason_start + body_rows

    # 4) [최종 판단] 행
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
    final_label = ws.cell(row=row, column=1)
    final_label.value = "[최종 판단]"
    final_label.font = Font(bold=True)
    final_label.fill = header_fill
    final_label.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=10)
    final_val = ws.cell(row=row, column=3)
    final_val.value = result
    final_val.font = Font(bold=True)
    final_val.alignment = Alignment(horizontal="left", vertical="center")

    # 전체 블록 테두리
    end_row = row
    set_border_range(start_row, 1, end_row, 10, outer_thick=True)

    return end_row + 2  # 다음 블록 시작 행


def export_structured_report_to_excel(output_path: str, report_descriptions: dict):
    """
    reports + report_descriptions 를 이용해서
    - 1번 시트: 전체 요약
    - 2번 시트: 구조화된 상세 (지금 수정한 UI)
    - 3번 시트: 원본문 상세
    형태의 엑셀을 생성.
    """
    wb = Workbook()

    # -------------------- 1) 요약 시트 --------------------
    ws_summary = wb.active
    ws_summary.title = "전체점검_요약"
    
    # 색상 정의 (연한색)
    light_red_fill = PatternFill(fill_type="solid", fgColor="FFE6E6")  # 연한 빨강 (취약)
    light_green_fill = PatternFill(fill_type="solid", fgColor="E6F4EA")  # 연한 초록 (양호)
    dark_red_font = Font(color="C00000", bold=True)  # 진한 빨강 글자
    dark_green_font = Font(color="00B050", bold=True)  # 진한 초록 글자
    
    # 결과 카운트 변수
    count_vuln = 0  # 취약
    count_good = 0  # 양호

    # 먼저 데이터를 수집하여 카운트
    for r in sorted(reports, key=_code_sort_key):
        code = r.get("code", "")
        if not code.startswith("U-"):
            continue
        result = r.get("result", "")
        if result == "취약":
            count_vuln += 1
        elif result == "양호":
            count_good += 1

    # 1) 요약 표 (상단에 배치)
    ws_summary.append(["점검결과 요약", "", ""])
    summary_header_row = ws_summary.max_row
    ws_summary.merge_cells(f'A{summary_header_row}:C{summary_header_row}')
    summary_header_cell = ws_summary.cell(row=summary_header_row, column=1)
    summary_header_cell.value = "점검결과 요약"
    summary_header_cell.font = Font(bold=True, size=12)
    summary_header_cell.alignment = Alignment(horizontal="center", vertical="center")
    summary_header_cell.fill = PatternFill(fill_type="solid", fgColor="D3D3D3")
    
    # 테두리 스타일 정의
    thick_border = Side(style="medium", color="000000")
    thin_border = Side(style="thin", color="000000")
    
    # 헤더 테두리 (상단/좌측/우측 굵은선)
    summary_header_cell.border = Border(
        top=thick_border,
        bottom=thick_border,
        left=thick_border,
        right=thick_border
    )
    
    # 요약 내용 행
    ws_summary.append(["취약", count_vuln, "건"])
    vuln_row = ws_summary.max_row
    vuln_cell_a = ws_summary.cell(row=vuln_row, column=1)
    vuln_cell_b = ws_summary.cell(row=vuln_row, column=2)
    vuln_cell_c = ws_summary.cell(row=vuln_row, column=3)
    vuln_cell_a.value = "취약"
    vuln_cell_b.value = count_vuln
    vuln_cell_c.value = "건"
    vuln_cell_a.fill = light_red_fill
    vuln_cell_b.fill = light_red_fill
    vuln_cell_c.fill = light_red_fill
    vuln_cell_a.font = dark_red_font
    vuln_cell_b.font = dark_red_font
    vuln_cell_c.font = dark_red_font
    vuln_cell_a.alignment = Alignment(horizontal="center", vertical="center")
    vuln_cell_b.alignment = Alignment(horizontal="center", vertical="center")
    vuln_cell_c.alignment = Alignment(horizontal="center", vertical="center")
    
    # 취약 행 테두리 적용 (좌측/우측 굵은선, 중간 구분선)
    vuln_cell_a.border = Border(
        left=thick_border,
        right=thick_border,
        top=thin_border,
        bottom=thin_border
    )
    vuln_cell_b.border = Border(
        left=thick_border,
        right=thick_border,
        top=thin_border,
        bottom=thin_border
    )
    vuln_cell_c.border = Border(
        left=thick_border,
        right=thick_border,
        top=thin_border,
        bottom=thick_border
    )
    
    ws_summary.append(["양호", count_good, "건"])
    good_row = ws_summary.max_row
    good_cell_a = ws_summary.cell(row=good_row, column=1)
    good_cell_b = ws_summary.cell(row=good_row, column=2)
    good_cell_c = ws_summary.cell(row=good_row, column=3)
    good_cell_a.value = "양호"
    good_cell_b.value = count_good
    good_cell_c.value = "건"
    good_cell_a.fill = light_green_fill
    good_cell_b.fill = light_green_fill
    good_cell_c.fill = light_green_fill
    good_cell_a.font = dark_green_font
    good_cell_b.font = dark_green_font
    good_cell_c.font = dark_green_font
    good_cell_a.alignment = Alignment(horizontal="center", vertical="center")
    good_cell_b.alignment = Alignment(horizontal="center", vertical="center")
    good_cell_c.alignment = Alignment(horizontal="center", vertical="center")
    
    # 양호 행 테두리 적용 (좌측/우측 굵은선, 하단 굵은선)
    good_cell_a.border = Border(
        left=thick_border,
        right=thick_border,
        top=thin_border,
        bottom=thick_border
    )
    good_cell_b.border = Border(
        left=thick_border,
        right=thick_border,
        top=thin_border,
        bottom=thick_border
    )
    good_cell_c.border = Border(
        left=thick_border,
        right=thick_border,
        top=thin_border,
        bottom=thick_border
    )
    
    # 2) 빈 행 추가 (간격)
    ws_summary.append([""])
    
    # 3) 상세 점검 결과 헤더
    ws_summary.append(["점검번호", "점검 사항", "판단"])
    header_row = ws_summary.max_row
    for col in range(1, 4):
        cell = ws_summary.cell(row=header_row, column=col)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill(fill_type="solid", fgColor="D3D3D3")
        # 헤더 테두리 적용 (굵은선)
        cell.border = Border(
            top=thick_border,
            bottom=thick_border,
            left=thick_border,
            right=thick_border
        )

    # 4) 상세 점검 데이터
    data_rows = []
    for r in sorted(reports, key=_code_sort_key):
        code = r.get("code", "")
        if not code.startswith("U-"):
            continue
        result = r.get("result", "")
        ws_summary.append([
            code,
            r.get("title", ""),
            result,
        ])
        data_rows.append(ws_summary.max_row)
        
        # 방금 추가한 행의 판단 셀(C열)에 색상 적용
        row_num = ws_summary.max_row
        result_cell = ws_summary.cell(row=row_num, column=3)
        if result == "취약":
            result_cell.fill = light_red_fill
            result_cell.font = dark_red_font
        elif result == "양호":
            result_cell.fill = light_green_fill
            result_cell.font = dark_green_font
        result_cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # 모든 셀에 테두리 적용
        for col in range(1, 4):
            cell = ws_summary.cell(row=row_num, column=col)
            # 마지막 행은 하단 굵은선, 나머지는 일반선
            is_last_row = (row_num == data_rows[-1])
            cell.border = Border(
                top=thin_border,
                bottom=thick_border if is_last_row else thin_border,
                left=thick_border if col == 1 else thin_border,
                right=thick_border if col == 3 else thin_border
            )
            if col != 3:  # 판단 칼럼은 이미 색상이 있으니 스킵
                cell.alignment = Alignment(horizontal="center" if col == 1 else "left", vertical="center")

    ws_summary.column_dimensions["A"].width = 10
    ws_summary.column_dimensions["B"].width = 60
    ws_summary.column_dimensions["C"].width = 12

    # -------------------- 2) 구조화 상세 시트 --------------------
    ws_detail = wb.create_sheet("상세_구조화")
    # 열 너비 약간 넉넉하게
    widths = [12, 12, 60, 12, 12, 12, 12, 12, 12, 12]
    for idx, w in enumerate(widths, start=1):
        ws_detail.column_dimensions[get_column_letter(idx)].width = w

    cur_row = 1
    for r in sorted(reports, key=_code_sort_key):
        code = r.get("code", "")
        if not code.startswith("U-"):
            continue
        cur_row = _write_structured_block(ws_detail, cur_row, r, report_descriptions)

    wb.save(output_path)


# 현재 호스트 이름과 전체 결과를 저장할 전역 리스트
hostname = os.uname().nodename if hasattr(os, 'uname') else "unknown"
try:
    hostname = os.uname().nodename if hasattr(os, 'uname') else os.environ.get('COMPUTERNAME', 'unknown')
except:
    hostname = os.environ.get('COMPUTERNAME', 'unknown')
results = []

# 보고서용 구조화된 데이터
reports = []

def add_report(report: dict):
    """
    보고서용 상세 정보 한 건 추가.
    report 형식 예시:
    {
        "code": "U-44",
        "title": "root 이외의 UID가 '0' 금지",
        "check_content": "점검내용",
        "purpose": "점검목적",
        "risk": "보안위협",
        "criteria": "판단기준",
        "current_status": "현재상황",
        "result": "양호/취약/점검필요",
        "action": "조치방법"
    }
    """
    reports.append(report)


def print_check_start(code: str, title: str):
    """
    표준화된 점검 시작 메시지 출력
    예: "  → [U-44] root 이외의 UID가 '0' 금지 점검 중..."
    """
    try:
        print(f"  → [{code}] {title} 점검 중...")
    except Exception:
        # fallback
        print(f"  → [{code}] 점검 중...")

# ---------------------------------------------------------
# 공통 유틸 함수들
# ---------------------------------------------------------

def read_file(file_path):
    """
    주어진 파일 경로를 한 줄씩 읽어서 리스트로 반환한다.
    - 파일이 없거나 읽기 실패 시 빈 리스트를 반환한다.
    """
    if not os.path.exists(file_path):
        return []
    try:
        with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
            return f.readlines()
    except:
        return []

def grep_file(file_path, pattern):
    """
    파일에서 주어진 정규식 패턴과 매칭되는 줄만 추출한다.
    - # 으로 시작하는 주석 줄과 빈 줄은 무시한다.
    - pattern이 None 또는 빈 문자열이면, 주석/빈 줄을 제외한 모든 줄을 반환한다.
    """
    lines = read_file(file_path)
    matched = []
    for line in lines:
        # 주석/빈 줄 스킵
        if line.strip().startswith('#') or not line.strip():
            continue

        if pattern and re.search(pattern, line, re.IGNORECASE):
            matched.append(line.rstrip())
        elif not pattern:
            matched.append(line.rstrip())
    return matched

def save_result(check_name, content):
    """
    개별 점검 항목 결과를 전역 results 리스트에 저장한다.
    - check_name : 항목 이름 (예: [U-09] 패스워드 최소 사용기간 설정)
    - content    : 사람이 읽을 수 있는 멀티라인 문자열
    """
    results.append({
        'name': check_name,
        'content': content,
        'time': datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    })

def write_results_to_file():
    """
    지금까지 저장된 모든 점검 결과(results)를
    'security_check_<hostname>_<YYYYMMDD>_<HHMMSS>.txt' 파일로 저장한다.
    """
    date = datetime.datetime.now().strftime("%Y%m%d")
    time = datetime.datetime.now().strftime("%H%M%S")
    output_file = f"security_check_{hostname}_{date}_{time}.txt"
    
    try:
        with open(output_file, 'w', encoding='utf-8') as f:
            f.write("=" * 70 + "\n")
            f.write("리눅스 보안 점검 결과\n")
            f.write("=" * 70 + "\n")
            f.write(f"호스트명: {hostname}\n")
            f.write(f"점검 일시: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write("=" * 70 + "\n\n")
            
            for result in results:
                f.write("\n" + "=" * 70 + "\n")
                f.write(f"{result['name']}\n")
                f.write("=" * 70 + "\n")
                f.write(f"[점검 시간: {result['time']}]\n\n")
                f.write(result['content'])
                f.write("\n\n")
            
            f.write("\n" + "=" * 70 + "\n")
            f.write("점검 완료\n")
            f.write(f"총 {len(results)}개 항목 점검 완료\n")
            f.write("=" * 70 + "\n")
        
        print(f"\n[✓] 점검 결과가 '{output_file}' 파일로 저장되었습니다.")
    except Exception as e:
        print(f"\n[!] 파일 저장 실패: {e}")

# ---------------------------------------------------------
# U-01 : root 계정 원격 접속 제한 (SSHD PermitRootLogin)
# ---------------------------------------------------------

def check_u01_root_remote():
    """
    [U-01] root 계정 SSH 원격 접속 제한 점검
    - /etc/ssh/sshd_config 에서 PermitRootLogin 설정을 확인한다.
    - PermitRootLogin no 이면 '양호', 그 외는 '취약'으로 판단한다.
    - 단, SSH 서버(daemon)가 설치/동작하지 않는 경우는 '양호'로 본다.
    """
    title = "[U-01] root 계정 SSH 원격 접속 제한"
    content = []
    
    print("  → [U-01] root 계정 SSH 원격 접속 제한 설정 확인 중...")
    
    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append("[U-01] root 계정 SSH 원격 접속 제한")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : /etc/ssh/sshd_config 파일에서 PermitRootLogin 설정 여부 확인")
    content.append("점검목적 : root 계정의 직접적인 SSH 원격 접속을 제한하여 비인가 접근 방지")
    content.append("보안위협 : root 계정 원격 접속 허용 시 무차별 대입 공격(brute force) 등 직접 공격 위험 증가")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : PermitRootLogin no 로 설정된 경우 또는 SSH 서버를 사용하지 않는 경우")
    content.append("  - 취약 : SSH 서버 사용 + PermitRootLogin 이 없거나 yes/forced-commands-only 등으로 설정된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) SSH 서버(daemon) 사용 여부 확인 (sshd 프로세스/바이너리)")
    content.append("  2) /etc/ssh/sshd_config 파일 존재 여부 확인")
    content.append("  3) PermitRootLogin 설정 라인 탐색")
    content.append("  4) 설정값이 'no'인지 확인")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) SSH 서버 사용 여부 및 SSH 설정 파일 (/etc/ssh/sshd_config) 점검")
    content.append("")
    
    sshd_config = "/etc/ssh/sshd_config"
    overall_status = "취약"
    current_value_desc = ""

    # -------------------------------------------------
    # 1) SSH 서버 사용 여부 확인
    # -------------------------------------------------
    import subprocess

    sshd_running = False
    sshd_binary_exists = False

    # 1-1) 프로세스 확인
    try:
        ps_out = subprocess.check_output(
            ["ps", "-ef"],
            text=True,
            stderr=subprocess.DEVNULL
        )
        for line in ps_out.splitlines():
            if "sshd" in line and "grep" not in line:
                sshd_running = True
                break
    except Exception:
        # ps 실패해도 무시 (다음 체크로 대체)
        pass

    # 1-2) 바이너리 존재 확인
    for candidate in ["/usr/sbin/sshd", "/usr/bin/sshd", "/sbin/sshd"]:
        if os.path.exists(candidate):
            sshd_binary_exists = True
            break

    # -------------------------------------------------
    # 2) sshd_config 존재 여부 + PermitRootLogin 점검
    # -------------------------------------------------
    if not os.path.exists(sshd_config):
        content.append("   [점검 결과]")
        content.append(f"   - {sshd_config} 파일을 찾을 수 없습니다.")
        content.append("")

        # SSH 서버 자체를 안 쓰는 경우 → 양호 처리
        if not sshd_running and not sshd_binary_exists:
            content.append("   [판단]")
            content.append("   - [✓] 양호: SSH 서버(daemon)가 설치/동작하지 않는 것으로 보입니다.")
            content.append("           → root 계정 SSH 원격 접속 경로가 존재하지 않음.")
            overall_status = "양호"
            current_value_desc = "SSH 서버 미사용 (sshd 미설치/비활성)"
        else:
            # sshd는 있는데 설정파일이 없음 → 환경 이상, 점검 필요/취약
            content.append("   [판단]")
            content.append("   - [!] 점검 필요: SSH 서버는 사용 중인 것으로 보이나, sshd_config 파일이 없습니다.")
            content.append("           → 실제 SSH 설정 경로를 확인하여 root 접속 제한 여부를 재점검해야 합니다.")
            overall_status = "점검필요"
            current_value_desc = "SSH 서버 사용 중으로 추정되나 sshd_config 미존재 (환경 점검 필요)"
    else:
        content.append("   [점검 결과]")
        content.append(f"   - {sshd_config} 파일 존재")
        
        lines = read_file(sshd_config)
        permit_value = None
        raw_line_saved = None

        for raw in lines:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            if line.lower().startswith("permitrootlogin"):
                parts = line.split()
                if len(parts) >= 2:
                    permit_value = parts[1].lower()
                else:
                    permit_value = ""
                raw_line_saved = raw.rstrip()
                break
        
        if raw_line_saved:
            content.append(f"   - 설정 라인: {raw_line_saved}")
        
        content.append("")
        content.append("   [판단]")
        
        if permit_value is None:
            content.append("   - [!] 취약: PermitRootLogin 설정이 존재하지 않습니다.")
            content.append("     기본값으로 root 접속이 허용될 수 있습니다.")
            overall_status = "취약"
            current_value_desc = "PermitRootLogin 설정 없음 (기본값)"
        elif permit_value == "no":
            content.append("   - [✓] 양호: PermitRootLogin no 로 설정되어 있습니다.")
            content.append("     root 계정의 직접 SSH 접속이 금지됨.")
            overall_status = "양호"
            current_value_desc = "PermitRootLogin no 설정됨"
        else:
            content.append(f"   - [!] 취약: PermitRootLogin 이 '{permit_value}' 로 설정되어 있습니다.")
            content.append("     root 계정의 SSH 접속이 허용되고 있습니다.")
            overall_status = "취약"
            current_value_desc = f"PermitRootLogin {permit_value} (접속 허용 상태)"
    
    content.append("")
    content.append("⇒ 권장값 : PermitRootLogin no")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    
    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    
    save_result(title, "\n".join(content))
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-02 : 패스워드 복잡성 설정
# ---------------------------------------------------------
def check_u02_password_complexity():
    """
    [U-02] 패스워드 복잡성 설정
    - /etc/security/pwquality.conf의 복잡성 설정값을 확인한다.
    - lcredit/ucredit/dcredit/ocredit/-1 이고 minlen=8 이상이면 '양호'
    """
    title = "[U-02] 패스워드 복잡성 설정"
    content = []
    
    print("  → [U-02] 패스워드 복잡성 설정 확인 중...")
    
    content.append("[U-02] 패스워드 복잡성 설정")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : /etc/security/pwquality.conf 파일에서 패스워드 복잡성 요구사항 설정 확인")
    content.append("점검목적 : 강력한 패스워드 정책을 통해 무차별 대입 공격(brute force) 저항성 강화")
    content.append("보안위협 : 약한 패스워드 정책으로 인한 계정 탈취 위험 증가")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : lcredit, ucredit, dcredit, ocredit이 -1로 설정되고 minlen이 8 이상인 경우")
    content.append("  - 취약 : 설정이 없거나 권장값보다 낮게 설정된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) /etc/security/pwquality.conf 파일 존재 확인")
    content.append("  2) 소문자(lcredit), 대문자(ucredit), 숫자(dcredit), 특수문자(ocredit) 요구사항 확인")
    content.append("  3) 최소 길이(minlen) 설정 확인")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) 패스워드 복잡성 설정 파일 점검")
    content.append("")
    
    password_config = "/etc/security/pwquality.conf"
    overall_status = "양호"
    current_value_desc = ""
    
    if not os.path.exists(password_config):
        content.append("   [점검 결과]")
        content.append(f"   - {password_config} 파일을 찾을 수 없습니다.")
        content.append("")
        content.append("   [판단]")
        content.append("   - [!] 취약: 패스워드 복잡성 설정 파일이 존재하지 않습니다.")
        overall_status = "취약"
        current_value_desc = "설정 파일 없음"
    else:
        content.append("   [점검 결과]")
        
        lines = read_file(password_config)
        expected = {
            "lcredit": "-1",
            "ucredit": "-1",
            "dcredit": "-1",
            "ocredit": "-1",
            "minlen": "8",
        }
        found = {k: None for k in expected.keys()}
        
        for raw in lines:
            line = raw.strip()
            if not line or line.startswith("#") or '=' not in line:
                continue
            
            key, value = line.split("=", 1)
            key = key.strip().lower()
            value_str = value.strip()
            
            if key in expected:
                content.append(f"   - {key}: {value_str}")
                found[key] = value_str
        
        content.append("")
        content.append("   [판단]")
        
        all_ok = True
        for key, exp_val in expected.items():
            if found[key] is None:
                content.append(f"   - [!] {key} 설정 없음 (권장: {key}={exp_val})")
                all_ok = False
            elif found[key] == exp_val or (key == "minlen" and int(found[key]) >= int(exp_val)):
                content.append(f"   - [✓] {key}: {found[key]} (적절함)")
            else:
                content.append(f"   - [!] {key}: {found[key]} (권장: {exp_val})")
                all_ok = False
        
        if all_ok:
            overall_status = "양호"
            current_value_desc = "모든 복잡성 요구사항이 적절히 설정됨"
            content.append("   - 패스워드 복잡성 설정이 적절합니다.")
        else:
            overall_status = "취약"
            current_value_desc = "패스워드 복잡성 요구사항이 부족함"
            content.append("   - 패스워드 복잡성 요구사항이 부족합니다.")
    
    content.append("")
    content.append("⇒ 권장값 : lcredit=-1, ucredit=-1, dcredit=-1, ocredit=-1, minlen=8")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    
    save_result(title, "\n".join(content))
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-03 : 계정 잠금 임계값 설정
# ---------------------------------------------------------
def check_u03_set_account_lock_thresholds():
    """
    [U-03] 계정 잠금 임계값 설정
    - 실패한 로그인 시도 횟수 제한 설정 확인
    """
    title = "[U-03] 계정 잠금 임계값 설정"
    content = []
    
    print("  → [U-03] 계정 잠금 임계값 설정 확인 중...")
    
    content.append("[U-03] 계정 잠금 임계값 설정")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 실패한 로그인 시도에 대한 계정 잠금 정책 설정 확인")
    content.append("점검목적 : 무차별 대입 공격(brute force)으로 인한 계정 해킹 방지")
    content.append("보안위협 : 계정 잠금 정책이 없으면 공격자가 무제한 로그인 시도 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : faillock 또는 pam 설정에서 계정 잠금 정책이 활성(주석 아님)된 경우")
    content.append("  - 취약 : 관련 파일이 없거나, 설정이 모두 주석 처리/미설정인 경우")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) 계정 잠금 정책 설정 확인")
    content.append("")
    
    overall_status = "취약"
    current_value_desc = "계정 잠금 정책 설정 상태 미확인"
    
    faillock_conf = "/etc/security/faillock.conf"
    pam_common = "/etc/pam.d/common-auth"
    
    faillock_exists = os.path.exists(faillock_conf)
    pam_exists = os.path.exists(pam_common)

    # -------------------------------
    # 1) faillock.conf 실제 정책 확인
    # -------------------------------
    faillock_active_rules = []
    faillock_read_error = None

    if faillock_exists:
        try:
            with open(faillock_conf, "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    s = line.strip()
                    # 주석, 빈줄은 무시
                    if not s or s.startswith("#"):
                        continue
                    # 계정 잠금 관련 옵션(deny, even_deny_root, unlock_time 등)이 들어간 실제 라인만 수집
                    if "deny=" in s or "even_deny_root" in s or "unlock_time" in s:
                        faillock_active_rules.append(s)
        except Exception as e:
            faillock_read_error = str(e)

    # -------------------------------
    # 2) /etc/pam.d/common-auth 정책 확인
    # -------------------------------
    pam_active_rules = []
    pam_read_error = None

    if pam_exists:
        try:
            with open(pam_common, "r", encoding="utf-8", errors="ignore") as f:
                for line in f:
                    s = line.strip()
                    if not s or s.startswith("#"):
                        continue
                    lower = s.lower()
                    # pam_faillock.so 또는 pam_tally2.so 에 deny 옵션이 붙은 실제 라인
                    if ("pam_faillock.so" in lower or "pam_tally2.so" in lower) and "deny=" in lower:
                        pam_active_rules.append(s)
        except Exception as e:
            pam_read_error = str(e)

    # -------------------------------
    # 3) 점검 결과 출력
    # -------------------------------
    content.append("   [점검 결과]")
    content.append(f"   - faillock.conf 파일 존재 여부 : {faillock_exists}")
    if faillock_read_error:
        content.append(f"   - faillock.conf 읽기 오류 : {faillock_read_error}")
    else:
        if faillock_exists:
            if faillock_active_rules:
                content.append("   - faillock.conf 내 활성 계정 잠금 규칙:")
                for r in faillock_active_rules:
                    content.append(f"       {r}")
            else:
                content.append("   - faillock.conf 존재하지만, 활성(주석 아님) 계정 잠금 규칙(deny, unlock_time 등)을 발견하지 못함.")

    content.append(f"   - /etc/pam.d/common-auth 파일 존재 여부 : {pam_exists}")
    if pam_read_error:
        content.append(f"   - common-auth 읽기 오류 : {pam_read_error}")
    else:
        if pam_exists:
            if pam_active_rules:
                content.append("   - common-auth 내 활성 pam 계정 잠금 규칙(pam_faillock/pam_tally2 + deny):")
                for r in pam_active_rules:
                    content.append(f"       {r}")
            else:
                content.append("   - common-auth 존재하지만, pam_faillock/pam_tally2에 deny 옵션이 있는 활성 라인을 발견하지 못함.")
    content.append("")
    content.append("   [판단]")

    # -------------------------------
    # 4) 최종 판단 로직
    # -------------------------------
    has_active_policy = bool(faillock_active_rules or pam_active_rules)

    if faillock_read_error or pam_read_error:
        # 파일은 있는데 읽기 자체가 안 되면 보수적으로 취약/점검필요 쪽으로 본다
        overall_status = "점검필요"
        current_value_desc = "설정 파일 읽기 오류로 계정 잠금 정책 여부 확인 불가"
        content.append("   - [!] 점검필요: 일부 설정 파일을 읽지 못해 계정 잠금 정책 적용 여부를 확인할 수 없습니다.")
    else:
        if has_active_policy:
            overall_status = "양호"
            current_value_desc = "faillock/pam 설정에서 계정 잠금 정책이 활성화된 것으로 판단됨"
            content.append("   - [✓] 양호: faillock.conf 또는 pam 설정에서 활성(주석 아님) 계정 잠금 규칙이 확인되었습니다.")
        else:
            # 파일이 없거나, 있더라도 전부 주석/미설정이면 취약
            overall_status = "취약"
            if not faillock_exists and not pam_exists:
                current_value_desc = "faillock.conf 및 common-auth 모두 부재 → 계정 잠금 정책 미구현 가능성이 높음"
                content.append("   - [!] 취약: faillock.conf와 common-auth 파일이 모두 없거나 계정 잠금 정책이 전혀 설정되지 않은 것으로 보입니다.")
            else:
                current_value_desc = "설정 파일은 있지만 계정 잠금 관련 활성 규칙이 없음(전부 주석 또는 미설정)"
                content.append("   - [!] 취약: 관련 설정 파일은 존재하지만, 계정 잠금 관련 활성 규칙(deny 등)을 찾지 못했습니다.")

    content.append("")
    content.append("⇒ 권장값 : faillock.conf 또는 /etc/pam.d/common-auth 등에서 deny, unlock_time 등 계정 잠금 정책을 활성(주석 해제) 상태로 설정해야 함")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # Excel / 통합 리포트용
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    
    save_result(title, "\n".join(content))
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-04 : 패스워드 파일 보호
# ---------------------------------------------------------
def check_u04_password_file_protection():
    """
    [U-04] 패스워드 파일 보호
    - /etc/passwd 파일에서 root 계정의 패스워드 필드가 'x'인지 확인
    """
    title = "[U-04] 패스워드 파일 보호"
    content = []
    
    print("  → [U-04] 패스워드 파일 보호 설정 확인 중...")
    
    content.append("[U-04] 패스워드 파일 보호")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : /etc/passwd 파일에서 root 계정의 패스워드 필드가 'x' (shadow 사용)인지 확인")
    content.append("점검목적 : 암호화된 패스워드를 /etc/shadow로 분리하여 접근 제한")
    content.append("보안위협 : /etc/passwd에 직접 패스워드 해시가 저장되면 누구나 읽을 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : root 계정의 패스워드 필드가 'x'로 설정된 경우")
    content.append("  - 취약 : root 계정의 패스워드 필드가 'x'가 아닌 경우")
    content.append("")
    content.append("<판단근거>")
    content.append("1) /etc/passwd 파일에서 root 계정 라인 확인 (주석 제외)")
    content.append("")
    
    passwd_file = "/etc/passwd"
    overall_status = "양호"
    current_value_desc = ""
    
    if not os.path.exists(passwd_file):
        content.append("   [점검 결과]")
        content.append(f"   - {passwd_file} 파일을 찾을 수 없습니다.")
        content.append("")
        content.append("   [판단]")
        content.append("   - [!] 취약: 패스워드 파일이 존재하지 않습니다.")
        overall_status = "취약"
        current_value_desc = "파일 없음"
    else:
        content.append("   [점검 결과]")
        
        lines = read_file(passwd_file)

        root_pw_field = None
        found_root_line = None
        
        for raw in lines:
            line = raw.strip()

            # 🔥 주석은 완전히 무시
            if not line or line.startswith("#"):
                continue
            
            # root 계정 라인만 탐지
            if line.startswith("root:"):
                parts = line.split(":")
                if len(parts) >= 2:
                    root_pw_field = parts[1]
                    found_root_line = line
                break
        
        content.append("")

        # =================================================================
        # [판단]
        # =================================================================
        content.append("   [판단]")

        if found_root_line:
            content.append(f"   - root 계정 라인: {found_root_line}")
        else:
            content.append("   - [!] root 계정 라인을 찾지 못함 (주석 제외 검색 기준)")
            overall_status = "취약"
            current_value_desc = "root 라인 없음"
        
        if root_pw_field is None:
            # root 라인이 없음 → 취약
            content.append("   - [!] 취약: root 패스워드 필드를 찾을 수 없습니다.")
            overall_status = "취약"
            current_value_desc = "root 패스워드 필드 없음"
        elif root_pw_field == 'x':
            content.append("   - [✓] 양호: root 계정의 패스워드가 'x'로 설정되어 있음")
            content.append("     (패스워드는 /etc/shadow 파일에 안전하게 저장됨)")
            overall_status = "양호"
            current_value_desc = "패스워드 필드 = 'x' (shadow 사용)"
        else:
            content.append(f"   - [!] 취약: root 계정의 패스워드 필드가 '{root_pw_field}'로 설정됨")
            content.append("     → 암호 해시가 /etc/passwd 노출 위험")
            overall_status = "취약"
            current_value_desc = f"패스워드 필드 = '{root_pw_field}' (shadow 미사용)"
    
    content.append("")
    content.append("⇒ 권장값 : root 계정의 패스워드 필드 = 'x'")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    
    save_result(title, "\n".join(content))
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-05 :  root홈, 패스 디렉터리 권한 및 패스 설정
# ---------------------------------------------------------
def check_u05_root_path_has_dot_improved():
    '''
    [U-05]  root홈, 패스 디렉터리 권한 및 패스 설정
    root 계정의 PATH 환경변수에 “.”이(마침표) 포함되어 있는지 점검
    양호 : PATH 환경변수에 “.” 이 맨 앞이나 중간에 포함되지 않은 경우
    취약 : PATH 환경변수에 “.” 이 맨 앞이나 중간에 포함되어 있는 경우
    '''

    title = "[U-05] root PATH 환경변수에 현재 디렉터리(.) 포함 여부"
    content = []
    content.append("## root 계정 PATH 환경변수 내 '.' 포함 여부 확인")
    print("  → [U-05]  root홈, 패스 디렉터리 권한 및 패스 설정 확인 중...")
    
    path = os.environ.get("PATH", "")
    content.append(f"[*] 현재 PATH: {path}")
    if path == "":
        content.append("    [!] 취약: 환경변수에 PATH관련 정보가 없습니다.")
    else:
        elements = path.split(":")
        has_dot = False
        has_empty = False

        for e in elements:
            if e == ".":
                has_dot = True
            if e == "":
                # 빈 항목도 쉘에서는 현재 디렉터리로 취급될 수 있음
                has_empty = True

        if has_dot or has_empty:
            content.append("    [!] 취약: PATH에 현재 디렉터리(.) 또는 빈 항목이 포함되어 있습니다.")
            content.append("        - PATH 설정에서 '.' 또는 연속된 '::' 구문을 제거하는 것이 권장됩니다.")
            overall_status = "취약"
        else:
            content.append("    [✓] 양호: PATH에 현재 디렉터리(.)가 포함되어 있지 않습니다.")
            overall_status = "양호"
    
    # Excel 통합 및 결과 저장
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-06 :  파일 및 디렉터리 소유자 설정
# ---------------------------------------------------------
def check_u06_file_directory_owner():
    '''
    [U-06] 소유자 불분명한 파일이나 디렉터리 점검
    '''
    title = "[U-06] 소유자/그룹이 존재하지 않는 파일 점검"
    content = []
    print("  → [U-06] 소유자/그룹이 존재하지 않는 파일 점검 중...")
    
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 소유자나 그룹이 존재하지 않는 파일/디렉터리 탐색")
    content.append("점검목적 : 고아 파일 정리로 권한 관리 강화")
    content.append("")
    
    content.append("<판단근거>")

    try:
        result = subprocess.run(
            ["find", "/", "-nogroup", "-print"],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        nogroup_paths = [line.strip() for line in result.stdout.splitlines() if line.strip()]
        result = subprocess.run(
            ["find", "/", "-nouser", "-print"],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        nouser_paths = [line.strip() for line in result.stdout.splitlines() if line.strip()]

        overall_status = "양호" if (not nouser_paths and not nogroup_paths) else "취약"
        
        content.append(f"   소유자 없는 파일: {len(nouser_paths)}개")
        content.append(f"   그룹 없는 파일: {len(nogroup_paths)}개")
        
        if not nouser_paths and not nogroup_paths:
            content.append("   [✓] 양호: 소유자/그룹 없는 파일이 없습니다.")
        else:
            content.append("   [!] 취약: 소유자/그룹 없는 파일이 존재합니다.")
            if nouser_paths:
                content.append("   소유자 없는 파일 (상위 5개):")
                for p in nouser_paths[:5]:
                    content.append(f"     - {p}")
            if nogroup_paths:
                content.append("   그룹 없는 파일 (상위 5개):")
                for p in nogroup_paths[:5]:
                    content.append(f"     - {p}")
    except Exception as e:
        content.append(f"   [!] 점검 실패: {e}")
        overall_status = "점검필요"
    
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-07 :   /etc/passwd 파일 소유자 및 권한 설정
# ---------------------------------------------------------
def check_u07_passwd_owner_permission():
    '''
    /etc/passwd 파일 권한 적절성 점검
    /etc/passwd 파일의 임의적인 변경을 차단하기 위함을 통해 비인가자가 권
    한 상승하는 것을 막기 위함
    양호 : /etc/passwd 파일의 소유자가 root이고, 권한이 644 이하인 경우
    취약 : /etc/passwd 파일의 소유자가 root가 아니거나, 권한이 644 이하가 아닌 
    경우
    '''
    content = []
    content.append("## /etc/passwd 파일 권한 적절성 점검")
    print("  → [U-07]/etc/passwd 파일 소유자 및 권한 설정 파일 점검 중...")
    is_vulnerable =False
    
    if not os.path.exists("/etc/passwd"):
        # 👉 여기 수정: 잘못된 f-string → 그냥 문자열
        content.append("[!] /etc/passwd 파일을 찾을 수 없습니다.")
        return "[U-07] /etc/passwd 파일 권한 적절성 점검", "\n".join(content)
        
    result = subprocess.run(
        ["ls","-l","/etc/passwd"],
        stdout = subprocess.PIPE,
        text=True
    )
    passwd_content = [line.strip() for line in result.stdout.split(' ') if line.strip()]
    '''
    passwd결과
    ['-rw-r--r--', '1', 'root', 'root', '2873', 'Nov', '29', '13:40', '/etc/passwd']

    u09_content.append("    [!] 취약: PASS_MIN_DAYS 값 파싱 실패")
    (f"    [✓] 양호: 최소 사용기간이 {days}일로 설정되어 있습니다.")
    '''
    who = ["user","group","other"]
    permission_value = [6,4,4]
    permission = [
        passwd_content[0][1:4],
        passwd_content[0][4:7],
        passwd_content[0][7:]
    ]
    owner = {
        "user" : passwd_content[2],
        "group" : passwd_content[3]
    }
    for i in range(len(permission_value)):
        c = 4
        r = 0
        for j in permission[i] :
            if j != '-':
                r = r+c
            c = c/2 
        if permission_value[i] < r:
            is_vulnerable = True
            content.append(f"    [!] 취약: {who[i]}의 권한이 권장값 : {permission_value[i]}이상입니다, 현재 {who[i]}설정값 : {permission[i]}")
        else:
            content.append(f"    [!] 양호: {who[i]}의 권한이 권장값입니다")
            
    if passwd_content[2] == 'root':
        content.append(f"    [!] 양호: /etc/passwd 파일의 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: /etc/passwd 파일의 소유자가 권장 소유자인 root가 아닙니다, 현재 소유자{passwd_content[2]}")

    if passwd_content[3] == 'root':
        content.append(f"    [!] 양호: /etc/passwd 파일의 그룹 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: /etc/passwd 파일의 그룹 소유자가 권장 그룹 소유자인 root가 아닙니다, 현재 소유 그룹{passwd_content[3]}")
    
    # Excel 통합 및 결과 저장
    title = "[U-07] /etc/passwd 파일 소유자 및 권한 설정"
    overall_status = "취약" if is_vulnerable else "양호"
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-08 :   /etc/shadow 파일 소유자 및 권한 설정
# ---------------------------------------------------------
def check_u08_shadow_owner_permission():
    '''
    /etc/shadow 파일 권한 적절성 점검
    ...
    '''
    content = []
    is_vulnerable = False # 취약 발견시 True가 되도록
    content.append("## /etc/shadow 파일 권한 적절성 점검")
    print("  → [U-08]/etc/shadow 파일 소유자 및 권한 설정 파일 점검 중...")
    
    if not os.path.exists("/etc/shadow"):
        # 👉 여기 수정
        content.append("[!] /etc/shadow 파일을 찾을 수 없습니다.")
        return "[U-08] /etc/shadow 파일 권한 적절성 점검", "\n".join(content)
        
    result = subprocess.run(
        ["ls","-l","/etc/shadow"],
        stdout = subprocess.PIPE,
        text=True
    )
    passwd_content = [line.strip() for line in result.stdout.split(' ') if line.strip()]
    
    who = ["user","group","other"]
    permission_value = [4,0,0]
    permission = [
        passwd_content[0][1:4],
        passwd_content[0][4:7],
        passwd_content[0][7:]
    ]
    owner = {
        "user" : passwd_content[2],
        "group" : passwd_content[3]
    }
    for i in range(len(permission_value)):
        c = 4
        r = 0
        for j in permission[i] :
            if j != '-':
                r = r+c
            c = c/2
        if permission_value[i] < r:
            is_vulnerable = True
            content.append(f"    [!] 취약: {who[i]}의 권한이 권장값 : {permission_value[i]}이상입니다, 현재 {who[i]}설정값 : {permission[i]}")
        else:
            content.append(f"    [!] 양호: {who[i]}의 권한이 권장값입니다")
            
    if passwd_content[2] == 'root':
        content.append(f"    [!] 양호: /etc/passwd 파일의 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: /etc/passwd 파일의 소유자가 권장 소유자인 root가 아닙니다, 현재 소유자{passwd_content[2]}")

    if passwd_content[3] == 'shadow':
        content.append(f"    [!] 양호: /etc/passwd 파일의 그룹 소유자가 shadow입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: /etc/passwd 파일의 그룹 소유자가 권장 그룹 소유자인 shadow가 아닙니다, 현재 소유 그룹{passwd_content[3]}")
    
    # Excel 통합 및 결과 저장
    title = "[U-08] /etc/shadow 파일 소유자 및 권한 설정"
    overall_status = "취약" if is_vulnerable else "양호"
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-09 :   /etc/hosts 파일 소유자 및 권한 설정
# ---------------------------------------------------------
def check_u09_host_owner_permission():
    '''
    /etc/hosts 파일 권한 적절성 점검
    /etc/hosts 파일의 임의적인 변경을 차단하기 위함을 통해 비인가자가 권
    한 상승하는 것을 막기 위함
    양호 : /etc/hosts 파일의 소유자가 root이고, 권한이 600 이하인 경우
    취약 : /etc/hosts 파일의 소유자가 root가 아니거나, 권한이 600 이하가 아닌 
    경우
    '''
    content = []
    content.append("## /etc/hosts 파일 권한 적절성 점검")
    print("  → [U-09]/etc/hosts 파일 소유자 및 권한 설정 파일 점검 중...")
    is_vulnerable = False
    
    if not os.path.exists("/etc/hosts"):
        # 👉 여기 수정
        content.append("[!] /etc/hosts 파일을 찾을 수 없습니다.")
        return "[U-09] /etc/hosts 파일 권한 적절성 점검", "\n".join(content)
        
    result = subprocess.run(
        ["ls","-l","/etc/hosts"],
        stdout = subprocess.PIPE,
        text=True
    )
    passwd_content = [line.strip() for line in result.stdout.split(' ') if line.strip()]
    
    who = ["user","group","other"]
    permission_value = [6,0,0]
    permission = [
        passwd_content[0][1:4],
        passwd_content[0][4:7],
        passwd_content[0][7:]
    ]
    owner = {
        "user" : passwd_content[2],
        "group" : passwd_content[3]
    }
    for i in range(len(permission_value)):
        c = 4
        r = 0
        for j in permission[i] :
            if j != '-':
                r = r+c
            c = c/2
        if permission_value[i] < r:
            is_vulnerable = True
            content.append(f"    [!] 취약: {who[i]}의 권한이 권장값 : {permission_value[i]}이상입니다, 현재 {who[i]}설정값 : {permission[i]}")
        else:
            content.append(f"    [!] 양호: {who[i]}의 권한이 권장값입니다")
            
    if passwd_content[2] == 'root':
        content.append(f"    [!] 양호: /etc/hosts 파일의 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: /etc/hosts 파일의 소유자가 권장 소유자인 root가 아닙니다, 현재 소유자{passwd_content[2]}")

    if passwd_content[3] == 'root':
        content.append(f"    [!] 양호: /etc/hosts 파일의 그룹 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: /etc/hosts 파일의 그룹 소유자가 권장 그룹 소유자인 root가 아닙니다, 현재 소유 그룹{passwd_content[3]}")
    
    # Excel 통합 및 결과 저장
    title = "[U-09] /etc/hosts 파일 소유자 및 권한 설정"
    overall_status = "취약" if is_vulnerable else "양호"
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-10 :   /etc/inetd.conf 파일 소유자 및 권한 설정
# ---------------------------------------------------------
# ---------------------------------------------------------
# U-10 : /etc/inetd.conf + systemd 유닛 파일 소유자 및 권한 설정
# ---------------------------------------------------------
def check_u10_inetd_and_systemd_units():
    """
    [U-10] 네트워크 서비스 데몬 설정파일 소유자 및 권한 설정
    - 구형: /etc/inetd.conf (inetd/xinetd 기반)
    - 현대: systemd unit 파일 (/lib/systemd/system/*.service, *.socket 등)
    - 의도: 네트워크/시스템 서비스의 "실행 설정" 파일이 비인가자에 의해 수정되지 않도록
      root 소유 + 644 이하로 관리되는지 확인.
    """

    code = "U-10"
    title = "[U-10] 네트워크 서비스 설정파일 소유자 및 권한 설정 (inetd & systemd)"
    print_check_start(code, title)

    content = []
    content.append(f"[{code}] 네트워크 서비스 설정파일 소유자 및 권한 설정 (inetd & systemd)")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 :")
    content.append("  - 구형 inetd 환경: /etc/inetd.conf 파일 소유자 및 권한 점검")
    content.append("  - 현대 systemd 환경: 활성화된 서비스/소켓의 unit 파일 소유자 및 권한 점검")
    content.append("점검목적 :")
    content.append("  - 네트워크/시스템 서비스 설정파일 임의 변경을 방지하여 비인가 서비스 실행 및 권한 오남용 차단")
    content.append("보안위협 :")
    content.append("  - 설정파일이 일반 사용자/그룹 쓰기 가능하면, 서비스 추가/변조를 통해 권한 상승 및 악성 서비스 기동 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 :")
    content.append("      · /etc/inetd.conf 미사용 또는 존재 시 소유자 root, 권한 640 이하")
    content.append("      · 활성화된 systemd unit 파일(서비스/소켓)의 소유자가 root, 권한이 644 이하")
    content.append("  - 취약 : 위 기준을 만족하지 않는 설정파일이 하나라도 존재하는 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) /etc/inetd.conf 존재 시 소유자 및 퍼미션(모드) 점검")
    content.append("  2) systemctl list-unit-files 로 활성화(enabled) 서비스/소켓 목록 수집")
    content.append("  3) 각 unit에 대해 systemctl show -p FragmentPath 로 실제 설정파일 경로 확인")
    content.append("  4) 설정파일 소유자(root) 및 권한(644 이하) 여부 점검")
    content.append("")
    content.append("<판단근거>")

    # -------------------------------
    # 1) /etc/inetd.conf 점검 (있으면)
    # -------------------------------
    inetd_path = "/etc/inetd.conf"
    bad_items = []  # 취약/이상 설정파일 목록

    if os.path.exists(inetd_path):
        try:
            st = os.stat(inetd_path)
            mode = st.st_mode & 0o777
            uid = st.st_uid
            owner_name = pwd.getpwuid(uid).pw_name
            perm_sym = stat.filemode(st.st_mode)
            perm_oct = f"{mode:04o}"

            content.append(f"- [inetd] {inetd_path} 파일 존재")
            content.append(f"    · 소유자 : {owner_name} (UID={uid})")
            content.append(f"    · 권한   : {perm_sym} ({perm_oct})")

            owner_ok = (owner_name == "root")
            perm_ok = (mode <= 0o640)

            if owner_ok:
                content.append("    · 소유자 기준: [✓] root")
            else:
                content.append(f"    · 소유자 기준: [!] root 아님 (현재: {owner_name})")
            if perm_ok:
                content.append("    · 권한 기준 : [✓] 640 이하")
            else:
                content.append(f"    · 권한 기준 : [!] 640 초과 (현재: {perm_oct})")

            if not (owner_ok and perm_ok):
                bad_items.append(f"{inetd_path} (owner={owner_name}, mode={perm_oct})")

        except Exception as e:
            content.append(f"- [inetd] {inetd_path} 점검 중 예외 발생: {e}")
            bad_items.append(f"{inetd_path} (stat error: {e})")
    else:
        content.append("- [inetd] /etc/inetd.conf 파일이 존재하지 않습니다. (대부분의 현대 Ubuntu 환경에서 정상)")

    # -------------------------------
    # 2) systemd unit 파일 점검
    # -------------------------------
    content.append("\n- [systemd] 활성화된 서비스/소켓 unit 파일 소유자 및 권한 점검")

    enabled_units = []

    def collect_units(unit_type: str):
        """systemd unit 파일 목록 수집 (service / socket)"""
        try:
            out = subprocess.check_output(
                ["systemctl", "list-unit-files", f"--type={unit_type}", "--state=enabled"],
                text=True,
                stderr=subprocess.DEVNULL,
            )
        except Exception:
            return []

        units = []
        for line in out.splitlines():
            line = line.strip()
            if not line or line.startswith("UNIT FILE") or line.startswith("-") or line.startswith("Listed"):
                continue
            # 예: "ssh.service                            enabled"
            parts = line.split()
            if not parts:
                continue
            name = parts[0]
            if name.endswith(f".{unit_type}"):
                units.append(name)
        return units

    svc_units = collect_units("service")
    sock_units = collect_units("socket")
    enabled_units = svc_units + sock_units

    content.append(f"    · 활성화된 service unit 수 : {len(svc_units)}개")
    content.append(f"    · 활성화된 socket  unit 수 : {len(sock_units)}개")

    def get_fragment_path(unit_name: str):
        """systemctl show로 unit 파일 실제 경로(FragmentPath) 조회"""
        try:
            out = subprocess.check_output(
                ["systemctl", "show", unit_name, "-p", "FragmentPath", "--value"],
                text=True,
                stderr=subprocess.DEVNULL,
            ).strip()
            return out if out and out != "n/a" else None
        except Exception:
            return None

    checked_count = 0
    for unit in enabled_units:
        frag = get_fragment_path(unit)
        if not frag or not os.path.exists(frag):
            # unit이 템플릿이거나 동적으로 생성된 경우도 있음 → 참고용만 남기고 취약으로 보진 않음
            continue

        checked_count += 1
        try:
            st = os.stat(frag)
            mode = st.st_mode & 0o777
            uid = st.st_uid
            owner_name = pwd.getpwuid(uid).pw_name
            perm_oct = f"{mode:04o}"

            owner_ok = (owner_name == "root")
            perm_ok = (mode <= 0o644)

            if not (owner_ok and perm_ok):
                bad_items.append(f"{frag} (unit={unit}, owner={owner_name}, mode={perm_oct})")

        except Exception as e:
            bad_items.append(f"{frag} (unit={unit}, stat error={e})")

    content.append(f"    · 실제 파일 존재 및 점검 수행 unit 수 : {checked_count}개")

    # -------------------------------
    # 3) 최종 판정
    # -------------------------------
    content.append("\n[최종 판정]")

    if not bad_items:
        overall_status = "양호"
        content.append(" - [✓] 양호 : inetd 및 systemd 기준으로 취약한 설정파일이 발견되지 않았습니다.")
    else:
        overall_status = "취약"
        content.append(" - [!] 취약 : 다음 설정파일들의 소유자/권한이 기준에 미달합니다.")
        for b in bad_items[:20]:
            content.append(f"    · {b}")
        if len(bad_items) > 20:
            content.append(f"    · ... 등 총 {len(bad_items)}개 파일")

    # Excel/보고서 통합
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content
    )
    save_result(title, "\n".join(content))

    return title, "\n".join(content)

# ---------------------------------------------------------
# U-11 :   /etc/rsyslog 파일 소유자 및 권한 설정
# ---------------------------------------------------------
def check_u11_syslog_owner_permission():
    '''
    /etc/rsyslog.conf 파일 권한 적절성 점검
    /etc/rsyslog.conf 파일의 임의적인 변경을 차단하기 위함을 통해 비인가자가 권
    한 상승하는 것을 막기 위함
    양호 : /etc/rsyslog.conf 파일의 소유자가 root이고, 권한이 640 이하인 경우
    취약 : /etc/rsyslog.conf 파일의 소유자가 root가 아니거나, 권한이 640 이하가 아닌 
    경우
    '''

    etc_addr = "/etc/rsyslog.conf"
    content = []
    content.append(f"## {etc_addr} 파일 권한 적절성 점검")
    print(f"  → [U-11]{etc_addr} 파일 소유자 및 권한 설정 파일 점검 중...")
    is_vulnerable = False
    
    if not os.path.exists(etc_addr):
        content.append(f"[!] {etc_addr} 파일을 찾을 수 없습니다.")
        return "[U-11] {etc_addr} 파일 권한 적절성 점검", "\n".join(content)
        
    result = subprocess.run(
        ["ls","-l",etc_addr],
        stdout = subprocess.PIPE,
        text=True
    )
    passwd_content = [line.strip() for line in result.stdout.split(' ') if line.strip()]
    
    who = ["user","group","other"]
    permission_value = [6,4,0]
    permission = [
        passwd_content[0][1:4],
        passwd_content[0][4:7],
        passwd_content[0][7:]
    ]
    owner = {
        "user" : passwd_content[2],
        "group" : passwd_content[3]
    }
    for i in range(len(permission_value)):
        c = 4
        r = 0
        for j in permission[i] :
            if j != '-':
                r = r+c
            c = c/2
        if permission_value[i] < r:
            is_vulnerable = True
            content.append(f"    [!] 취약: {who[i]}의 권한이 권장값 : {permission_value[i]}이상입니다, 현재 {who[i]}설정값 : {permission[i]}")
        else:
            content.append(f"    [!] 양호: {who[i]}의 권한이 권장값입니다")
            
    if passwd_content[2] == 'root':
        content.append(f"    [!] 양호: {etc_addr} 파일의 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: {etc_addr} 파일의 소유자가 권장 소유자인 root가 아닙니다, 현재 소유자{passwd_content[2]}")

    if passwd_content[3] == 'root':
        content.append(f"    [!] 양호: {etc_addr} 파일의 그룹 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: {etc_addr} 파일의 그룹 소유자가 권장 그룹 소유자인 root가 아닙니다, 현재 소유 그룹{passwd_content[3]}")
    
    # Excel 통합 및 결과 저장
    title = "[U-11] /etc/rsyslog.conf 파일 소유자 및 권한 설정"
    overall_status = "취약" if is_vulnerable else "양호"
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-12 :   /etc/services 파일 소유자 및 권한 설정
# ---------------------------------------------------------
def check_u12_services_owner_permission():
    '''
    /etc/services 파일 권한 적절성 점검
    /etc/services 파일의 임의적인 변경을 차단하기 위함을 통해 비인가자가 권
    한 상승하는 것을 막기 위함
    양호 : /etc/services 파일의 소유자가 root이고, 권한이 644 이하인 경우
    취약 : /etc/services 파일의 소유자가 root가 아니거나, 권한이 644 이하가 아닌 
    경우
    '''

    etc_addr = "/etc/services"
    content = []
    content.append(f"## {etc_addr} 파일 권한 적절성 점검")
    print(f"  → [U-12]{etc_addr} 파일 소유자 및 권한 설정 파일 점검 중...")
    is_vulnerable = False
    
    if not os.path.exists(etc_addr):
        content.append(f"[!] {etc_addr} 파일을 찾을 수 없습니다.")
        return "[U-12] {etc_addr} 파일 권한 적절성 점검", "\n".join(content)
        
    result = subprocess.run(
        ["ls","-l",etc_addr],
        stdout = subprocess.PIPE,
        text=True
    )
    passwd_content = [line.strip() for line in result.stdout.split(' ') if line.strip()]
    
    who = ["user","group","other"]
    permission_value = [6,4,4]
    permission = [
        passwd_content[0][1:4],
        passwd_content[0][4:7],
        passwd_content[0][7:]
    ]
    owner = {
        "user" : passwd_content[2],
        "group" : passwd_content[3]
    }
    for i in range(len(permission_value)):
        c = 4
        r = 0
        for j in permission[i] :
            if j != '-':
                r = r+c
            c = c/2
        if permission_value[i] < r:
            is_vulnerable = True
            content.append(f"    [!] 취약: {who[i]}의 권한이 권장값 : {permission_value[i]}이상입니다, 현재 {who[i]}설정값 : {permission[i]}")
        else:
            content.append(f"    [!] 양호: {who[i]}의 권한이 권장값입니다")
            
    if passwd_content[2] == 'root':
        content.append(f"    [!] 양호: {etc_addr} 파일의 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: {etc_addr} 파일의 소유자가 권장 소유자인 root가 아닙니다, 현재 소유자{passwd_content[2]}")

    if passwd_content[3] == 'root':
        content.append(f"    [!] 양호: {etc_addr} 파일의 그룹 소유자가 root입니다")
    else:
        is_vulnerable = True
        content.append(f"    [!] 취약: {etc_addr} 파일의 그룹 소유자가 권장 그룹 소유자인 root가 아닙니다, 현재 소유 그룹{passwd_content[3]}")
    
    # Excel 통합 및 결과 저장
    title = "[U-12] /etc/services 파일 소유자 및 권한 설정"
    overall_status = "취약" if is_vulnerable else "양호"
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)


# ---------------------------------------------------------
# U-13: 불필요한 SUID/SGID 파일 점검
# ---------------------------------------------------------
def check_u13_unnecessary_suid_sgid():
    """
    [U-13] 불필요한 SUID/SGID 파일 점검
    """
    title = "[U-13] 불필요한 SUID/SGID 파일 점검"
    content = []
    
    print("  → [U-13] 불필요한 SUID/SGID 파일 점검 중...")
    
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 불필요한 SUID/SGID 파일 존재 여부 점검")
    content.append("점검목적 : SUID/SGID 비트가 설정된 불필요한 파일을 제거하여 권한 상승 공격 위험 최소화")
    content.append("보안위협 : SUID/SGID 파일이 취약점을 가지면 공격자가 해당 파일의 권한으로 시스템 침입 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 불필요한 SUID/SGID 파일이 없는 경우")
    content.append("  - 취약 : 불필요한 SUID/SGID 파일이 발견된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) 전체 SUID/SGID 파일 목록 확인")
    content.append('     - find / -xdev -user root -type f \\( -perm -4000 -o -perm -2000 \\)')
    content.append("  2) 불필요 파일 판단")
    content.append("     - dump, restore, at, lpr, newgrp, traceroute 등 불필요 파일 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("1) SUID/SGID 파일 검사")
    content.append("")
    
    unnecessary_list = [
        "/sbin/dump", "/sbin/restore", "/sbin/unix_chkpwd",
        "/usr/bin/at", "/usr/bin/lpq", "/usr/bin/lpq-lpd",
        "/usr/bin/lpr", "/usr/bin/lpr-lpd", "/usr/bin/lprm",
        "/usr/bin/lprm-lpd", "/usr/bin/newgrp",
        "/usr/sbin/lpc", "/usr/sbin/lpc-lpd", "/usr/sbin/traceroute"
    ]
    
    try:
        cmd = "find / -xdev -user root -type f \\( -perm -4000 -o -perm -2000 \\) 2>/dev/null"
        content.append(f"   [실행 명령]")
        content.append(f"   {cmd}")
        content.append("")
        content.append(f"   [실행 결과]")
        
        found_files = os.popen(cmd).read().strip().split("\n")
        found_files = [f for f in found_files if f.strip()]
        
        detected_unnecessary = [f for f in unnecessary_list if f in found_files]
        
        content.append(f"   - 전체 SUID/SGID 파일 수: {len(found_files)}개")
        content.append(f"   - 불필요한 SUID/SGID 파일 수: {len(detected_unnecessary)}개")
        
        if detected_unnecessary:
            overall_status = "취약"
            content.append("")
            content.append("   [불필요한 SUID/SGID 파일 목록]")
            for f in detected_unnecessary:
                try:
                    stat_info = os.stat(f)
                    mode = oct(stat_info.st_mode)[-3:]
                    content.append(f"   - {f} (권한: {mode})")
                except:
                    content.append(f"   - {f}")
        else:
            overall_status = "양호"
            content.append("")
            content.append("   [판단]")
            content.append("   - 점검된 불필요 SUID/SGID 파일이 모두 발견되지 않았음")
    except Exception as e:
        overall_status = "점검필요"
        content.append(f"   [오류] {e}")
    
    content.append("")
    content.append("[최종 판단]")
    content.append(f"  상태 : {overall_status}")
    if overall_status == "취약":
        content.append("  설명 : 불필요한 SUID/SGID 파일이 발견되었으므로 제거 권고")
    elif overall_status == "양호":
        content.append("  설명 : 불필요한 SUID/SGID 파일이 발견되지 않아 정상 상태")
    
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)


# ---------------------------------------------------------
# U-14: 홈 디렉터리 환경변수 파일 권한 점검
# ---------------------------------------------------------
def check_u14_home_directory_env_files():
    """
    [U-14] 홈 디렉터리 환경변수 파일 권한 점검
    """
    title = "[U-14] 홈 디렉터리 환경변수 파일 권한 점검"
    content = []
    
    print("  → [U-14] 홈 디렉터리 환경변수 파일 점검 중...")
    
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 홈 디렉터리 내 환경변수 파일(.profile, .bashrc 등)의 소유자 및 권한 점검")
    content.append("점검목적 : 환경변수 파일 조작을 통한 권한 상승 공격 방지")
    content.append("보안위협 : 그룹/기타 사용자에게 쓰기 권한이 있으면 파일 변조로 권한 상승 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 모든 환경변수 파일이 소유자만 쓰기 가능 (권한 ≤ 644)")
    content.append("  - 취약 : 그룹(G) 또는 기타(O)에 쓰기 권한이 있거나 권한이 644보다 큼")
    content.append("")
    content.append("점검 절차 :")
    content.append("  - 호스트 내 모든 사용자의 홈 디렉터리 식별")
    content.append("  - 환경변수 파일(.profile, .bashrc, .kshrc 등) 권한 검사")
    content.append("  - 그룹/기타 쓰기 권한 여부 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("1) 환경변수 파일 권한 점검")
    content.append("")
    
    env_files = [".profile", ".kshrc", ".cshrc", ".bashrc", ".bash_profile", ".login", ".exrc", ".netrc"]
    problem_list = []
    safe_count = 0
    
    try:
        home_dirs = []
        if os.path.exists("/home"):
            home_dirs.extend([f"/home/{d}" for d in os.listdir("/home") if os.path.isdir(f"/home/{d}")])
        if os.path.exists("/root"):
            home_dirs.append("/root")
        
        content.append(f"   [점검 대상 홈 디렉터리: {len(home_dirs)}개]")
        
        for home in home_dirs:
            for env_file in env_files:
                file_path = os.path.join(home, env_file)
                if not os.path.exists(file_path):
                    continue
                    
                stat_info = os.stat(file_path)
                mode = stat_info.st_mode & 0o777
                owner_uid = stat_info.st_uid
                
                try:
                    file_owner = pwd.getpwuid(owner_uid).pw_name
                except:
                    file_owner = str(owner_uid)
                
                # 그룹/기타 쓰기 권한 체크
                group_writable = bool(mode & 0o020)
                other_writable = bool(mode & 0o002)
                
                if group_writable or other_writable or (mode > 0o644):
                    problem_list.append({
                        'path': file_path,
                        'mode': oct(mode),
                        'owner': file_owner,
                        'group_w': group_writable,
                        'other_w': other_writable
                    })
                else:
                    safe_count += 1
        
        content.append(f"   - 안전한 파일: {safe_count}개")
        
        if problem_list:
            content.append(f"   - 취약한 파일: {len(problem_list)}개")
            content.append("")
            content.append("   [취약 파일 상세 정보]")
            for p in problem_list:
                content.append(f"   - {p['path']}")
                content.append(f"     권한: {p['mode']} (소유자: {p['owner']})")
                if p['group_w']:
                    content.append(f"     경고: 그룹 쓰기 권한 존재")
                if p['other_w']:
                    content.append(f"     경고: 기타 쓰기 권한 존재")
            overall_status = "취약"
        else:
            overall_status = "양호"
            content.append("   - 모든 환경변수 파일의 권한이 적절합니다.")
    except Exception as e:
        overall_status = "점검필요"
        content.append(f"   [오류] {e}")
    
    content.append("")
    content.append("[최종 판단]")
    content.append(f"  상태 : {overall_status}")
    if overall_status == "양호":
        content.append("  설명 : 홈 디렉터리 환경변수 파일이 적절하게 보호됨")
    else:
        content.append("  설명 : 환경변수 파일의 권한 문제 발견 - 즉시 수정 필요")
        content.append("  조치 : 각 취약 파일에 대해 다음 명령 실행")
        content.append("        chmod 644 [파일명]")
    
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)


# ---------------------------------------------------------
# U-15: World Writable 파일 점검
# ---------------------------------------------------------
def check_u15_world_writable_files():
    """
    [U-15] World Writable 파일 점검
    """
    title = "[U-15] World Writable 파일 점검"
    content = []
    
    print("  → [U-15] World Writable 파일 점검 중...")
    
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 불필요한 world writable 파일(권한 002) 존재 여부 점검")
    content.append("점검목적 : 파일 변조를 통한 시스템 보안 침해 방지")
    content.append("보안위협 : world writable 파일은 누구나 수정 가능하여 악성 코드 삽입 위험")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : world writable 파일이 없거나 필수 파일만 존재하는 경우")
    content.append("  - 취약 : 불필요한 world writable 파일이 존재하는 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  - 전체 파일 시스템에서 기타 쓰기 권한(002) 파일 검색")
    content.append("  - 시스템 필수 파일(/proc, /sys, /dev 등) 제외")
    content.append("  - 발견된 파일 목록 작성 및 분석")
    content.append("")
    content.append("<판단근거>")
    content.append("1) World Writable 파일 검색")
    content.append("   [실행 명령]")
    content.append("   find / -xdev -type f -perm -2 ! -path '/proc/*' ! -path '/sys/*' ! -path '/dev/*' 2>/dev/null")
    content.append("")
    
    try:
        cmd = "find / -xdev -type f -perm -2 ! -path '/proc/*' ! -path '/sys/*' ! -path '/dev/*' 2>/dev/null"
        found_files = os.popen(cmd).read().strip().split("\n")
        found_files = [f for f in found_files if f.strip()]
        
        content.append(f"   [점검 결과]")
        content.append(f"   - 발견된 World Writable 파일 수: {len(found_files)}개")
        
        if found_files:
            overall_status = "취약"
            content.append("")
            content.append("   [World Writable 파일 상세 정보]")
            for i, f in enumerate(found_files[:50]):
                if i == 0:
                    content.append(f"   - {f}")
                else:
                    content.append(f"   - {f}")
            if len(found_files) > 50:
                content.append(f"   ... 외 {len(found_files) - 50}개 파일")
            
            content.append("")
            content.append("   [분석]")
            content.append("   불필요한 world writable 파일 발견으로 파일 조작을 통한 보안 침해 위험 존재")
        else:
            overall_status = "양호"
            content.append("   - World Writable 파일이 발견되지 않았습니다.")
    except Exception as e:
        overall_status = "점검필요"
        content.append(f"   [오류] {e}")
    
    content.append("")
    content.append("[최종 판단]")
    content.append(f"  상태 : {overall_status}")
    if overall_status == "양호":
        content.append("  설명 : World Writable 파일이 없음 - 적절하게 관리됨")
    else:
        content.append("  설명 : World Writable 파일 발견 - 권한 수정 필요")
        content.append("  조치 : 각 파일의 권한을 644 또는 755로 변경")
        content.append("        find / -xdev -type f -perm -2 ! -path '/proc/*' ! -path '/sys/*' ! -path '/dev/*' -exec chmod o-w {} \\;")
    
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)


# ---------------------------------------------------------
# U-16: /dev에 존재하지 않는 device 파일 점검
# ---------------------------------------------------------
def check_u16_invalid_device_files():
    """
    [U-16] /dev에 존재하지 않는 device 파일 점검
    """
    title = "[U-16] /dev에 존재하지 않는 device 파일 점검"
    content = []
    
    print("  → [U-16] /dev 파일 점검 중...")
    
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : /dev 디렉터리 내 character/block device 파일이 아닌 파일 존재 여부 점검")
    content.append("점검목적 : 고아(orphan) device 파일 정리로 시스템 안정성 확보")
    content.append("보안위협 : 고아 device 파일은 권한 상승이나 시스템 접근에 악용 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : /dev 내 모든 파일이 character/block device 파일인 경우")
    content.append("  - 취약 : /dev 내 일반 파일이 발견된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  - /dev 디렉터리 내 모든 파일 확인")
    content.append("  - 각 파일의 타입 검사 (character vs regular file)")
    content.append("  - 일반 파일(regular file) 목록 작성")
    content.append("")
    content.append("<판단근거>")
    content.append("1) /dev 디렉터리 device 파일 타입 검사")
    content.append("   [실행 명령]")
    content.append("   find /dev -type f 2>/dev/null | xargs file {} \\;")
    content.append("")
    
    try:
        import stat as stat_module
        cmd = "find /dev -type f 2>/dev/null"
        dev_files = os.popen(cmd).read().strip().split("\n")
        dev_files = [f for f in dev_files if f.strip()]
        
        content.append(f"   [점검 결과]")
        content.append(f"   - 검사된 /dev 파일 수: {len(dev_files)}개")
        
        invalid_files = []
        for f in dev_files:
            try:
                st = os.stat(f)
                if not (stat_module.S_ISCHR(st.st_mode) or stat_module.S_ISBLK(st.st_mode)):
                    invalid_files.append(f)
            except:
                invalid_files.append(f)
        
        content.append(f"   - 존재하지 않는 device 파일: {len(invalid_files)}개")
        
        if invalid_files:
            overall_status = "취약"
            content.append("")
            content.append("   [존재하지 않는 device 파일 상세]")
            for f in invalid_files[:20]:
                content.append(f"   - {f}")
            if len(invalid_files) > 20:
                content.append(f"   ... 외 {len(invalid_files) - 20}개 파일")
            
            content.append("")
            content.append("   [분석]")
            content.append("   /dev 디렉터리에 일반 파일이 존재하는 것은 비정상적인 상태")
        else:
            overall_status = "양호"
            content.append("   - 모든 device 파일이 유효한 character/block device 파일입니다.")
    except Exception as e:
        overall_status = "점검필요"
        content.append(f"   [오류] {e}")
    
    content.append("")
    content.append("[최종 판단]")
    content.append(f"  상태 : {overall_status}")
    if overall_status == "양호":
        content.append("  설명 : /dev 디렉터리의 device 파일이 정상적으로 구성됨")
    else:
        content.append("  설명 : /dev 내 불필요한 파일 발견 - 제거 필요")
        content.append("  조치 : 비정상 파일 백업 후 제거")
        content.append("        rm -f [파일명]")
    
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)


# ---------------------------------------------------------
# U-17: $HOME/.rhosts, /etc/hosts.equiv 사용 금지
# ---------------------------------------------------------
def check_u17_rhosts_usage():
    """
    [U-17] $HOME/.rhosts, /etc/hosts.equiv 사용 금지
    """
    title = "[U-17] $HOME/.rhosts, /etc/hosts.equiv 사용 금지"
    content = []
    
    print("  → [U-17] rhosts 파일 점검 중...")
    
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : /etc/hosts.equiv 및 .rhosts 파일 사용 여부 점검")
    content.append("점검목적 : r-command 관련 보안 취약점 제거 및 비인가 원격 접속 방지")
    content.append("보안위협 : rhosts를 이용한 비인가 원격 접속, 권한 상승 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : /etc/hosts.equiv와 .rhosts 파일이 없거나 비활성화된 경우")
    content.append("  - 취약 : /etc/hosts.equiv 또는 .rhosts 파일이 존재하고 활성화된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  - /etc/hosts.equiv 파일 확인")
    content.append("  - 모든 사용자 홈 디렉터리의 .rhosts 파일 확인")
    content.append("  - 파일 내용에서 '+' 항목 확인 (wildcard 접속 허용 의미)")
    content.append("")
    content.append("<판단근거>")
    content.append("1) /etc/hosts.equiv 및 .rhosts 파일 점검")
    content.append("")
    
    vuln_reasons = []
    found_files = []
    
    try:
        # /etc/hosts.equiv 점검
        hosts_equiv = "/etc/hosts.equiv"
        if os.path.exists(hosts_equiv):
            found_files.append(hosts_equiv)
            try:
                st = os.stat(hosts_equiv)
                mode = oct(st.st_mode)[-3:]
                owner_uid = st.st_uid
                try:
                    owner = pwd.getpwuid(owner_uid).pw_name
                except:
                    owner = str(owner_uid)
                
                content.append(f"   [발견: /etc/hosts.equiv]")
                content.append(f"   - 소유자: {owner}")
                content.append(f"   - 권한: {mode}")
                
                if st.st_uid != 0 or (st.st_mode & 0o777) > 0o600:
                    vuln_reasons.append("/etc/hosts.equiv 설정 부적절 (권한 조정 필요)")
                
                with open(hosts_equiv, "r") as f:
                    lines = f.readlines()
                    for line in lines:
                        if line.strip().startswith('+') and not line.strip().startswith('#'):
                            vuln_reasons.append("/etc/hosts.equiv에 wildcard '+' 항목 존재 - 모든 호스트 허용")
                            content.append(f"   - 경고: Wildcard 접속 허용 설정 발견")
                            break
            except Exception as e:
                content.append(f"   - 오류: {e}")
        
        # $HOME/.rhosts 점검
        home_dirs = []
        if os.path.exists("/home"):
            try:
                home_dirs.extend([f"/home/{d}" for d in os.listdir("/home") if os.path.isdir(f"/home/{d}")])
            except:
                pass
        if os.path.exists("/root"):
            home_dirs.append("/root")
        
        rhosts_count = 0
        for home in home_dirs:
            rhosts = os.path.join(home, ".rhosts")
            if os.path.exists(rhosts):
                rhosts_count += 1
                found_files.append(rhosts)
                try:
                    st = os.stat(rhosts)
                    mode = oct(st.st_mode)[-3:]
                    
                    content.append(f"   [발견: {rhosts}]")
                    content.append(f"   - 권한: {mode}")
                    
                    if (st.st_mode & 0o777) > 0o600:
                        vuln_reasons.append(f"{home}/.rhosts 권한 부적절 (644 이상)")
                    
                    with open(rhosts, "r") as f:
                        lines = f.readlines()
                        for line in lines:
                            if line.strip().startswith('+') and not line.strip().startswith('#'):
                                vuln_reasons.append(f"{home}/.rhosts에 wildcard '+' 항목 존재")
                                content.append(f"   - 경고: Wildcard 접속 허용 설정 발견")
                                break
                except Exception as e:
                    content.append(f"   - 오류: {e}")
        
        content.append("")
        content.append("   [점검 요약]")
        content.append(f"   - 발견된 취약 파일: {len(found_files)}개")
        
        if vuln_reasons:
            overall_status = "취약"
            content.append(f"   - 취약 사유: {len(vuln_reasons)}개")
            content.append("")
            content.append("   [취약 상세 정보]")
            for reason in vuln_reasons:
                content.append(f"   - {reason}")
        else:
            if len(found_files) > 0:
                overall_status = "취약"
                content.append("   - 취약: .rhosts 또는 hosts.equiv 파일이 존재 (사용 금지 권고)")
            else:
                overall_status = "양호"
                content.append("   - .rhosts와 hosts.equiv 파일이 없음 - 안전한 상태")
    except Exception as e:
        overall_status = "점검필요"
        content.append(f"   [오류] {e}")
    
    content.append("")
    content.append("[최종 판단]")
    content.append(f"  상태 : {overall_status}")
    if overall_status == "양호":
        content.append("  설명 : .rhosts와 hosts.equiv 파일이 없음 - 보안 양호")
    else:
        content.append("  설명 : .rhosts 또는 hosts.equiv 파일이 존재하여 보안 위협")
        content.append("  조치 : 다음 명령으로 파일 제거 또는 비활성화")
        content.append("        rm -f /etc/hosts.equiv")
        content.append("        find /home -name .rhosts -exec rm -f {} \\;")
        content.append("        rm -f /root/.rhosts")
    
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)


# ---------------------------------------------------------
# U-18: 접속 IP 및 포트 제한 설정
# ---------------------------------------------------------
def check_u18_tcp_wrapper():
    """[U-18] 접속 IP 및 포트 제한 설정"""
    title = "[U-18] 접속 IP 및 포트 제한 설정"
    content = []
    
    print("  → [U-18] TCP Wrapper 점검 중...")
    
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : TCP Wrapper (/etc/hosts.allow, /etc/hosts.deny) 또는 iptables를 통한 접근 제어 설정 여부")
    content.append("점검목적 : 호스트 기반 접근 제어를 통해 비인가 접속 방지")
    content.append("보안위협 : 접근 제어가 없으면 모든 호스트에서 시스템 접근 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : /etc/hosts.allow, /etc/hosts.deny 설정되어 있거나 iptables 정책이 적용된 경우")
    content.append("  - 취약 : 접근 제어 설정이 없는 경우")
    content.append("")
    content.append("<판단근거>")
    content.append("1) TCP Wrapper 및 iptables 설정 확인")
    content.append("")
    
    try:
        has_wrapper = os.path.exists("/etc/hosts.allow") or os.path.exists("/etc/hosts.deny")
        has_iptables = os.path.exists("/etc/iptables") or os.path.exists("/etc/iptables.rules")
        
        content.append(f"   - /etc/hosts.allow 존재: {os.path.exists('/etc/hosts.allow')}")
        content.append(f"   - /etc/hosts.deny 존재: {os.path.exists('/etc/hosts.deny')}")
        content.append(f"   - /etc/iptables 존재: {os.path.exists('/etc/iptables')}")
        
        overall_status = "양호" if (has_wrapper or has_iptables) else "취약"
        
        content.append("")
        content.append("   [판단]")
        if has_wrapper:
            content.append("   - TCP Wrapper 설정이 구성되어 있음")
        if has_iptables:
            content.append("   - iptables 방화벽 정책이 적용되어 있음")
        if not (has_wrapper or has_iptables):
            content.append("   - 접근 제어 설정이 없음")
    except Exception as e:
        overall_status = "점검필요"
        content.append(f"   [오류] {e}")
    
    content.append("")
    content.append("[최종 판단]")
    content.append(f"  상태 : {overall_status}")
    if overall_status == "양호":
        content.append("  설명 : 접근 제어 정책이 적절하게 구성되어 있음")
    else:
        content.append("  설명 : TCP Wrapper 또는 iptables를 통한 접근 제어 설정 필요")
    add_result_from_title(title=title, overall_status=overall_status, content_lines=content)
    save_result(title, "\n".join(content))
    return title, "\n".join(content)


# ---------------------------------------------------------
# U-19: Finger 서비스 비활성화 점검
# ---------------------------------------------------------
def check_u19_finger_service():
    """
    [U-19] Finger 서비스 비활성화 점검

    - finger 패키지 설치 여부 확인
    - systemd 서비스 또는 소켓 활성 여부 확인
    - 활성 상태일 경우 '취약', 비활성 또는 미설치 시 '양호'
    """
    title = "[U-19] Finger 서비스 비활성화 점검"
    content = []

    print("  → [U-19] Finger 서비스 비활성화 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append("[U-19] Finger 서비스 비활성화 점검")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : Finger 서비스 패키지 설치 여부 및 서비스/소켓 활성화 여부 점검")
    content.append("점검목적 : Finger 서비스는 사용자 계정 정보를 외부에 노출할 가능성이 있으므로")
    content.append("          불필요한 정보 유출을 방지하기 위해 사용하지 않는 경우 반드시 비활성화하기 위함")
    content.append("보안위협 : Finger 서비스가 활성화된 경우, 공격자가 시스템 사용자 목록, 로그인 정보 등")
    content.append("           민감한 정보를 수집하여 추가 공격에 악용할 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : Finger 패키지가 설치되어 있지 않거나, 설치되어 있더라도 서비스/소켓이 비활성화된 경우")
    content.append("  - 취약 : Finger 서비스 또는 소켓이 활성(active) 상태인 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) Finger 패키지 설치 여부 확인")
    content.append("     - dpkg -l | grep -w finger")
    content.append("  2) Finger 서비스/소켓 활성 여부 확인")
    content.append("     - systemctl list-units --type=service | grep -i finger")
    content.append("     - systemctl list-units --type=socket | grep -i finger")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "Finger 서비스 상태를 확인하지 못함 (스크립트 실행 오류)"

    try:
        # -----------------------------
        # 1) finger 패키지 설치 여부
        # -----------------------------
        cmd_pkg = "dpkg -l | grep -w finger"
        rc, out = subprocess.getstatusoutput(cmd_pkg)

        content.append("1) Finger 패키지 설치 여부 확인")
        content.append("")
        content.append("   [실행 명령]")
        content.append(f"   {cmd_pkg}")
        content.append("")
        content.append("   [실행 결과]")
        if out.strip():
            for line in out.splitlines():
                content.append(f"   {line}")
            content.append("")
            content.append("   - finger 패키지가 시스템에 설치되어 있음.")
            finger_installed = True
        else:
            content.append("   (출력 없음)")
            content.append("")
            content.append("   - finger 패키지가 설치되어 있지 않은 것으로 확인됨.")
            finger_installed = False

        content.append("")

        # -----------------------------
        # 2) systemd 서비스/소켓 확인
        # -----------------------------
        if finger_installed:
            cmd_service = "systemctl list-units --type=service | grep -i finger"
            cmd_socket = "systemctl list-units --type=socket | grep -i finger"

            rc_svc, svc_out = subprocess.getstatusoutput(cmd_service)
            rc_sock, sock_out = subprocess.getstatusoutput(cmd_socket)

            content.append("2) Finger 서비스 및 소켓 활성 여부 확인")
            content.append("")
            content.append("   [Service 확인]")
            content.append(f"   {cmd_service}")
            if svc_out.strip():
                for line in svc_out.splitlines():
                    content.append(f"   {line}")
            else:
                content.append("   (출력 없음)")

            content.append("")
            content.append("   [Socket 확인]")
            content.append(f"   {cmd_socket}")
            if sock_out.strip():
                for line in sock_out.splitlines():
                    content.append(f"   {line}")
            else:
                content.append("   (출력 없음)")

            content.append("")

            if ("active" in svc_out) or ("active" in sock_out):
                content.append("   [판단]")
                content.append("   - Finger 관련 systemd 서비스 또는 소켓이 활성(active) 상태로 확인됨.")
                content.append("   - 외부로 사용자 정보가 노출될 수 있는 Finger 서비스가 사용 중인 상태임.")
                overall_status = "취약"
                current_value_desc = "Finger 서비스 또는 소켓이 활성 상태"
            else:
                content.append("   [판단]")
                content.append("   - Finger 서비스 및 소켓이 모두 비활성 상태로 확인됨.")
                overall_status = "양호"
                current_value_desc = "Finger 패키지는 설치되어 있으나 서비스/소켓 비활성 상태"
        else:
            content.append("   [판단]")
            content.append("   - Finger 패키지가 설치되어 있지 않아 서비스가 사용되지 않는 상태로 판단됨.")
            overall_status = "양호"
            current_value_desc = "Finger 패키지 미설치"

    except Exception as e:
        content.append("   [실행 오류]")
        content.append(f"   - 점검 과정 중 예외 발생: {e}")
        content.append("")
        content.append("   [판단]")
        content.append("   - Finger 서비스 상태를 자동으로 확인하지 못하였으므로 수동 점검이 필요함.")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "Finger 서비스 상태 자동 확인 실패"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- Finger 서비스가 설치되어 있지 않거나, 설치되어 있더라도 서비스 및 소켓이 비활성화된 상태로 확인됨.")
        content.append("- 가이드 기준에 따라 Finger 서비스 비활성화 상태에 해당하므로 보안상 양호한 상태로 판단됨.")
    elif overall_status == "취약":
        content.append("- Finger 서비스 또는 소켓이 활성 상태로 확인되어 사용자 정보 노출 위험이 존재함.")
        content.append("- 불필요한 Finger 서비스는 비활성화 또는 제거하는 것이 바람직함.")
    else:
        content.append("- Finger 서비스 상태를 자동으로 판단하지 못하여 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : Finger 서비스 미설치 또는 서비스/소켓 비활성화")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)

# ---------------------------------------------------------
# U-20: Anonymous FTP 비활성화
# ---------------------------------------------------------
def check_u20_anonymous_ftp():
    """
    [U-20] Anonymous FTP 비활성화 점검

    - /etc/passwd에서 ftp / anonymous 계정 존재 여부 확인
    - vsftpd.conf의 anonymous_enable 설정 확인
    - proftpd.conf의 Anonymous 블록 설정 확인
    """
    title = "[U-20] Anonymous FTP 비활성화 점검"
    content = []

    print("  → [U-20] Anonymous FTP 비활성화 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : FTP 서비스에서 익명(Anonymous) 접속 허용 여부 점검")
    content.append(
        "점검목적 : 익명 FTP 접속으로 인한 비인가자의 파일 열람 및 "
        "악성 파일 업로드 등을 방지하기 위해 Anonymous FTP 사용 여부를 점검함"
    )
    content.append(
        "보안위협 : Anonymous FTP가 활성화된 경우, 공격자가 인증 없이 시스템에 접근하여 "
        "중요 정보 유출, 악성 코드 업로드, 시스템 자원 남용 등의 보안 위협이 발생할 수 있음"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : Anonymous FTP 접속이 비활성화되어 있는 경우")
    content.append("  - 취약 : ftp/anonymous 계정이 존재하거나 FTP 서비스에서 익명 접속이 허용된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) /etc/passwd 파일에서 ftp 또는 anonymous 계정 존재 여부 확인")
    content.append("  2) vsftpd.conf 설정 파일의 anonymous_enable 값 확인")
    content.append("  3) proftpd.conf 설정 파일의 Anonymous 블록 설정 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "Anonymous FTP 설정 상태를 확인하지 못함"

    try:
        # -------------------------------------------------
        # 1) /etc/passwd - ftp / anonymous 계정 확인
        # -------------------------------------------------
        content.append("1) /etc/passwd 파일 계정 확인")
        passwd_file = "/etc/passwd"
        passwd_lines = read_file(passwd_file)

        ftp_account_line = None
        for line in passwd_lines:
            parts = line.split(":", 1)
            if not parts:
                continue
            account = parts[0].strip().lower()
            if account in ("ftp", "anonymous"):
                ftp_account_line = line.strip()
                break

        if ftp_account_line:
            content.append(f"   - ftp/anonymous 계정 발견: {ftp_account_line}")
            check_passwd = False
        else:
            content.append("   - ftp 또는 anonymous 계정이 존재하지 않음")
            check_passwd = True

        content.append("")

        # -------------------------------------------------
        # 2) vsftpd anonymous_enable 설정 확인
        # -------------------------------------------------
        content.append("2) vsftpd 설정 확인")
        vsftpd_conf = "/etc/vsftpd.conf"

        if not os.path.exists(vsftpd_conf):
            content.append("   - vsftpd.conf 파일이 존재하지 않음 (vsftpd 서비스 미사용)")
            check_vsftpd = True
        else:
            matched_any = grep_file(vsftpd_conf, r"anonymous_enable\s*=")

            if not matched_any:
                content.append("   - anonymous_enable 설정이 존재하지 않음 (기본값 NO 적용)")
                check_vsftpd = True
            else:
                matched_yes = grep_file(vsftpd_conf, r"anonymous_enable\s*=\s*YES")
                matched_no  = grep_file(vsftpd_conf, r"anonymous_enable\s*=\s*NO")

                if matched_yes:
                    content.append("   - anonymous_enable = YES 설정 확인됨")
                    check_vsftpd = False
                elif matched_no:
                    content.append("   - anonymous_enable = NO 설정 확인됨")
                    check_vsftpd = True
                else:
                    content.append("   - anonymous_enable 설정값이 명확하지 않음")
                    check_vsftpd = False

        content.append("")

        # -------------------------------------------------
        # 3) proftpd Anonymous 블록 확인
        # -------------------------------------------------
        content.append("3) proftpd 설정 확인")
        proftpd_conf = "/etc/proftpd.conf"

        if not os.path.exists(proftpd_conf):
            content.append("   - proftpd.conf 파일이 존재하지 않음 (proftpd 서비스 미사용)")
            check_proftpd = True
        else:
            matched_any = grep_file(proftpd_conf, r"<Anonymous\s+~ftp>")

            if not matched_any:
                content.append("   - Anonymous 블록이 존재하지 않음")
                check_proftpd = True
            else:
                with open(proftpd_conf, "r") as f:
                    file_content = f.read()

                block_pattern = r"<Anonymous\s+~ftp>(.*?)</Anonymous>"
                match = re.search(block_pattern, file_content, re.DOTALL | re.IGNORECASE)

                if match:
                    block = match.group(1)
                    user_found = re.search(r"^\s*User\s+\S+", block, re.MULTILINE | re.IGNORECASE)
                    alias_found = re.search(r"^\s*UserAlias\s+\S+", block, re.MULTILINE | re.IGNORECASE)

                    if user_found or alias_found:
                        content.append("   - Anonymous 블록 내 User 또는 UserAlias 설정 존재")
                        check_proftpd = False
                    else:
                        content.append("   - Anonymous 블록은 존재하나 익명 접근 설정 없음")
                        check_proftpd = True
                else:
                    content.append("   - Anonymous 블록 확인 불가")
                    check_proftpd = False

        # -------------------------------------------------
        # 종합 판단
        # -------------------------------------------------
        if check_passwd and check_vsftpd and check_proftpd:
            overall_status = "양호"
            current_value_desc = "Anonymous FTP 접속 비활성화"
        else:
            overall_status = "취약"
            current_value_desc = "Anonymous FTP 접속 활성 또는 관련 계정/설정 존재"

    except Exception as e:
        content.append("")
        content.append(f"[실행 오류] {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 예외 발생"

    # -------------------------------------------------
    # 종합 판단 서술
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- FTP 서비스에서 Anonymous 접속을 허용하는 설정이 확인되지 않음.")
        content.append("- 가이드 기준에 따라 Anonymous FTP 비활성화 상태로 판단됨.")
    elif overall_status == "취약":
        content.append("- Anonymous FTP 접속이 가능하거나 관련 계정/설정이 존재함.")
        content.append("- 보안상 위험하므로 즉시 비활성화가 필요함.")
    else:
        content.append("- 자동 점검에 실패하여 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : Anonymous FTP 접속 비활성화")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)

# ---------------------------------------------------------
# U-21: r 계열 서비스 비활성화 점검
# ---------------------------------------------------------
def check_u21_r_service():
    """
    [U-21] r 계열 서비스 비활성화 점검

    - rsh, rlogin, rexec 서비스 및 소켓 활성 여부 확인
    - 활성 상태 존재 시 '취약', 모두 비활성 시 '양호'
    """
    title = "[U-21] r 계열 서비스 비활성화 점검"
    content = []

    print("  → [U-21] r 계열 서비스 비활성화 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : rsh, rlogin, rexec 등 r 계열 원격 접속 서비스 비활성화 여부 점검")
    content.append(
        "점검목적 : r 계열 서비스는 인증 정보가 평문으로 전송되는 구조로 되어 있어 "
        "패킷 도청 및 세션 하이재킹 등 보안 위협에 취약하므로 사용 여부를 점검함"
    )
    content.append(
        "보안위협 : r 계열 서비스가 활성화된 경우, 공격자가 네트워크 상에서 "
        "인증 정보를 탈취하여 시스템에 비인가 접근을 시도할 수 있음"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : rsh, rlogin, rexec 서비스 및 소켓이 모두 비활성화된 경우")
    content.append("  - 취약 : r 계열 서비스 또는 소켓이 하나라도 활성(active) 상태인 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) systemd 서비스 목록에서 rsh, rlogin, rexec 활성 여부 확인")
    content.append("  2) systemd 소켓 목록에서 rsh, rlogin, rexec 활성 여부 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "r 계열 서비스 상태를 확인하지 못함"

    try:
        # -------------------------------------------------
        # 1) 점검 대상 r 서비스 목록
        # -------------------------------------------------
        r_services = ["rsh", "rlogin", "rexec"]
        active_services = []

        # -------------------------------------------------
        # 2) systemd 서비스 점검
        # -------------------------------------------------
        content.append("1) systemd 서비스 활성 여부 확인")

        for svc in r_services:
            cmd = f"systemctl list-units --type=service | grep -i {svc}"
            rc, out = subprocess.getstatusoutput(cmd)

            if rc == 0 and "active" in out:
                content.append(f"   - {svc} 서비스 활성 상태 확인됨")
                active_services.append(svc)
            else:
                content.append(f"   - {svc} 서비스 비활성 상태")

        content.append("")

        # -------------------------------------------------
        # 3) systemd 소켓 점검
        # -------------------------------------------------
        content.append("2) systemd 소켓 활성 여부 확인")

        for svc in r_services:
            cmd = f"systemctl list-units --type=socket | grep -i {svc}"
            rc, out = subprocess.getstatusoutput(cmd)

            if rc == 0 and "active" in out:
                content.append(f"   - {svc} 소켓 활성 상태 확인됨")
                if svc not in active_services:
                    active_services.append(svc)
            else:
                content.append(f"   - {svc} 소켓 비활성 상태")

        content.append("")

        # -------------------------------------------------
        # 판단
        # -------------------------------------------------
        content.append("[판단]")
        if active_services:
            content.append(
                "   - r 계열 서비스 또는 소켓이 활성 상태로 확인됨: "
                + ", ".join(active_services)
            )
            content.append("   - 인증 정보 노출 위험이 있는 r 계열 서비스가 사용 중인 상태임.")
            overall_status = "취약"
            current_value_desc = "r 계열 서비스 활성 상태 (" + ", ".join(active_services) + ")"
        else:
            content.append("   - r 계열 서비스 및 소켓이 모두 비활성 상태로 확인됨.")
            overall_status = "양호"
            current_value_desc = "r 계열 서비스 비활성화"

    except Exception as e:
        content.append("")
        content.append(f"[실행 오류] {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 예외 발생"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- rsh, rlogin, rexec 등 r 계열 서비스 및 소켓이 모두 비활성화된 상태로 확인됨.")
        content.append("- 가이드 기준에 따라 r 계열 서비스 비활성화 상태로 판단됨.")
    elif overall_status == "취약":
        content.append("- r 계열 서비스 또는 소켓이 활성화되어 인증 정보 노출 위험이 존재함.")
        content.append("- SSH 등 보안이 강화된 원격 접속 방식 사용을 권장함.")
    else:
        content.append("- 자동 점검에 실패하여 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : rsh, rlogin, rexec 등 r 계열 서비스 비활성화")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)



# ---------------------------------------------------------
# U-22: crond 파일 소유자 및 권한 설정 점검
# ---------------------------------------------------------
def check_u22_crond_permission():
    """
    [U-22] crond 파일 소유자 및 권한 설정 점검

    - cron 관련 주요 파일/디렉터리 소유자 및 권한 확인
    - cron.allow / cron.deny 설정 여부 확인
    """
    title = "[U-22] crond 파일 소유자 및 권한 설정 점검"
    content = []

    print("  → [U-22] crond 파일 소유자 및 권한 설정 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : cron 관련 파일 및 디렉터리의 소유자 및 권한 설정 적절성 점검")
    content.append(
        "점검목적 : cron 서비스는 정기 작업을 자동 수행하는 기능으로, 권한 설정이 "
        "부적절할 경우 일반 사용자가 작업을 등록하거나 악성 명령을 실행할 수 있어 "
        "보안 사고로 이어질 수 있으므로 접근 제어 설정 여부를 점검함"
    )
    content.append(
        "보안위협 : cron 파일의 소유자 또는 권한이 적절하지 않을 경우, "
        "비인가 사용자가 시스템 명령을 주기적으로 실행할 수 있음"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : cron 관련 파일 및 디렉터리가 root 소유이며 권한이 640 이하이고,")
    content.append("           cron.allow 또는 cron.deny 중 하나가 설정된 경우")
    content.append("  - 취약 : 소유자가 root가 아니거나 권한이 과도하게 설정되었거나,")
    content.append("           cron.allow / cron.deny 파일이 모두 없는 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) cron.allow 또는 cron.deny 파일 존재 여부 확인")
    content.append("  2) cron 관련 주요 파일 및 디렉터리의 소유자 확인")
    content.append("  3) cron 관련 주요 파일 및 디렉터리의 권한 설정 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "cron 관련 파일 권한 상태 확인 불가"

    try:
        # -------------------------------------------------
        # 1) 점검 대상 경로
        # -------------------------------------------------
        check_paths = [
            "/usr/bin/crontab",
            "/etc/crontab",
            "/etc/cron.allow",
            "/etc/cron.deny",
            "/etc/cron.hourly",
            "/etc/cron.daily",
            "/etc/cron.weekly",
            "/etc/cron.monthly",
            "/var/spool/cron",
            "/var/spool/cron/crontabs"
        ]

        def check_permission(path):
            st = os.stat(path)
            owner_uid = st.st_uid
            mode = stat.S_IMODE(st.st_mode)
            return owner_uid, mode

        vulnerable_items = []

        # -------------------------------------------------
        # 2) cron.allow / cron.deny 점검
        # -------------------------------------------------
        content.append("1) cron.allow / cron.deny 설정 여부 확인")

        cron_allow = os.path.exists("/etc/cron.allow")
        cron_deny = os.path.exists("/etc/cron.deny")

        if cron_allow:
            content.append("   - /etc/cron.allow 파일 존재 확인")
        elif cron_deny:
            content.append("   - /etc/cron.deny 파일 존재 확인")
        else:
            content.append("   - cron.allow 및 cron.deny 파일이 모두 존재하지 않음")
            vulnerable_items.append("cron 접근 제어 파일 미설정")

        content.append("")

        # -------------------------------------------------
        # 3) cron 파일/디렉터리 소유자 및 권한 점검
        # -------------------------------------------------
        content.append("2) cron 관련 파일 및 디렉터리 소유자/권한 점검")

        for path in check_paths:
            if not os.path.exists(path):
                content.append(f"   - {path} : 존재하지 않음 (점검 제외)")
                continue

            owner_uid, mode = check_permission(path)

            issue_found = False

            if owner_uid != 0:
                content.append(f"   - {path} : 소유자 root 아님")
                vulnerable_items.append(f"{path} 소유자 설정 미흡")
                issue_found = True

            if mode > 0o640:
                content.append(f"   - {path} : 권한 과다 설정 ({oct(mode)})")
                vulnerable_items.append(f"{path} 권한 과다 ({oct(mode)})")
                issue_found = True

            if not issue_found:
                content.append(f"   - {path} : 소유자 및 권한 적절 ({oct(mode)})")

        content.append("")

        # -------------------------------------------------
        # 판단
        # -------------------------------------------------
        content.append("[판단]")
        if vulnerable_items:
            content.append("   - 다음 항목에서 보안 설정 미흡 사항이 확인됨")
            for v in vulnerable_items:
                content.append(f"     · {v}")
            overall_status = "취약"
            current_value_desc = "cron 파일 권한 또는 접근 제어 설정 미흡"
        else:
            content.append("   - cron 관련 파일 및 디렉터리의 소유자와 권한이 적절하게 설정됨")
            overall_status = "양호"
            current_value_desc = "cron 접근 제어 및 권한 설정 적절"

    except Exception as e:
        content.append("")
        content.append(f"[실행 오류] {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 예외 발생"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- cron 관련 주요 파일 및 디렉터리의 소유자와 권한이 안전하게 설정됨.")
        content.append("- cron 접근 제어 설정이 적용되어 있어 비인가 사용자 접근 위험이 낮음.")
    elif overall_status == "취약":
        content.append("- cron 접근 제어 파일 또는 권한 설정에 취약한 구성 요소가 존재함.")
        content.append("- 비인가 사용자의 cron 작업 등록 및 악성 명령 실행 가능성이 있음.")
    else:
        content.append("- 자동 점검이 정상적으로 수행되지 않아 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : cron.allow 또는 cron.deny 설정 및 파일 소유자 root / 권한 640 이하")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)



# ---------------------------------------------------------
# U-23: DoS 공격에 취약한 서비스 비활성화 점검
# ---------------------------------------------------------
def check_u23_dos_vulnerable_services():
    """
    [U-23] DoS 공격에 취약한 서비스 비활성화 점검
    """
    title = "[U-23] DoS 공격에 취약한 서비스 비활성화 점검"
    content = []

    print("  → [U-23] DoS 공격에 취약한 서비스 비활성화 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : DoS 공격에 취약한 서비스의 활성화 여부 점검")
    content.append(
        "점검목적 : echo, chargen, daytime 등의 서비스는 과다한 응답을 유발하여 "
        "DoS(서비스 거부) 공격에 악용될 수 있으므로, 시스템에서 해당 서비스의 "
        "활성 여부를 점검함"
    )
    content.append(
        "보안위협 : DoS 공격에 취약한 서비스가 활성화되어 있을 경우, "
        "과도한 네트워크 트래픽으로 인해 시스템 가용성이 저하될 수 있음"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : DoS 공격에 취약한 서비스가 systemd, inetd, xinetd에서")
    content.append("           모두 비활성화되어 있는 경우")
    content.append("  - 취약 : DoS 공격에 취약한 서비스가 하나라도 활성화된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) systemd 서비스 및 소켓 활성 여부 확인")
    content.append("  2) /etc/inetd.conf 설정 확인")
    content.append("  3) /etc/xinetd.d 설정 파일 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "양호"
    current_value_desc = "DoS 취약 서비스 비활성화 상태"

    try:
        # -------------------------------------------------
        # 1) 점검 대상 서비스
        # -------------------------------------------------
        dos_services = [
            "echo",
            "discard",
            "daytime",
            "chargen",
            "ntp",
            "dns",
            "snmp",
            "smtp"
        ]

        active_services = []
        vulnerable_items = []

        # -------------------------------------------------
        # 2) systemd 서비스 / 소켓 점검
        # -------------------------------------------------
        content.append("1) systemd 서비스 및 소켓 활성 여부 확인")

        for svc in dos_services:
            rc, out = subprocess.getstatusoutput(
                f"systemctl list-units --all --type=service --type=socket | grep -i {svc}"
            )

            if rc == 0 and "active" in out.lower():
                active_services.append(svc)

        if active_services:
            unique_services = sorted(set(active_services))
            content.append(
                "   - 활성화된 서비스 발견: " + ", ".join(unique_services)
            )
            vulnerable_items.append(
                "systemd 활성 서비스: " + ", ".join(unique_services)
            )
        else:
            content.append("   - systemd 기준 활성화된 취약 서비스 없음")

        content.append("")

        # -------------------------------------------------
        # 3) inetd 설정 점검
        # -------------------------------------------------
        content.append("2) inetd 설정 파일 점검")

        if os.path.exists("/etc/inetd.conf"):
            lines = grep_file(
                "/etc/inetd.conf",
                "(" + "|".join(dos_services) + ")"
            )
            if lines:
                content.append("   - /etc/inetd.conf에 취약 서비스 설정 존재")
                vulnerable_items.append("inetd.conf 설정 존재")
            else:
                content.append("   - inetd.conf에 취약 서비스 설정 없음")
        else:
            content.append("   - /etc/inetd.conf 파일 없음 (inetd 미사용)")

        content.append("")

        # -------------------------------------------------
        # 4) xinetd 설정 점검
        # -------------------------------------------------
        content.append("3) xinetd 설정 파일 점검")

        if os.path.isdir("/etc/xinetd.d"):
            found = False
            for conf in os.listdir("/etc/xinetd.d"):
                conf_path = os.path.join("/etc/xinetd.d", conf)
                try:
                    lines = grep_file(
                        conf_path,
                        "(" + "|".join(dos_services) + ")"
                    )
                    if lines:
                        content.append(f"   - 취약 설정 발견: {conf_path}")
                        vulnerable_items.append(f"xinetd 설정: {conf_path}")
                        found = True
                except Exception:
                    continue

            if not found:
                content.append("   - xinetd 기반 취약 서비스 설정 없음")
        else:
            content.append("   - /etc/xinetd.d 디렉터리 없음 (xinetd 미사용)")

        content.append("")

        # -------------------------------------------------
        # 판단
        # -------------------------------------------------
        content.append("[판단]")
        if vulnerable_items:
            overall_status = "취약"
            current_value_desc = "DoS 취약 서비스 활성 또는 설정 존재"
            content.append("   - 다음 DoS 취약 서비스 활성 내역이 확인됨")
            for v in vulnerable_items:
                content.append(f"     · {v}")
        else:
            content.append("   - DoS 공격에 취약한 서비스가 모두 비활성화됨")

    except Exception as e:
        content.append("")
        content.append(f"[실행 오류] {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 예외 발생"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- DoS 공격에 취약한 서비스가 시스템에 활성화되어 있지 않음.")
        content.append("- 시스템 가용성 침해 위험이 낮은 상태임.")
    elif overall_status == "취약":
        content.append("- DoS 공격에 취약한 서비스가 활성화되어 있음.")
        content.append("- 불필요한 네트워크 서비스로 인한 가용성 저하 위험이 존재함.")
    else:
        content.append("- 자동 점검 실패로 인해 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : DoS 공격에 취약한 서비스 비활성화")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀/리포트 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)



# ---------------------------------------------------------
# U-24: NFS 서비스 비활성화 점검
# ---------------------------------------------------------
def check_u24_nfs_service():
    """
    [U-24] NFS 서비스 비활성화 점검

    - ps -ef 결과에서 NFS 관련 데몬(nfsd, statd, mountd, lockd 등) 실행 여부 확인
    - 하나라도 실행 중이면 '취약', 미실행 시 '양호'
    """
    title = "[U-24] NFS 서비스 비활성화 점검"
    content = []

    print("  → [U-24] NFS 서비스 비활성화 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : NFS(Network File System) 서비스 관련 데몬 실행 여부 점검")
    content.append(
        "점검목적 : NFS 서비스는 원격 파일 공유를 제공하므로, 불필요하게 활성화된 경우 "
        "비인가 접근 및 파일 시스템 노출 위험이 존재하여 사용 여부를 점검함"
    )
    content.append(
        "보안위협 : NFS 서비스가 활성화된 상태에서는 접근 제어 설정 미흡 시 "
        "중요 시스템 파일이 외부에 노출되거나 권한 상승 공격에 악용될 수 있음"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : NFS 관련 데몬이 실행되고 있지 않은 경우")
    content.append("  - 취약 : NFS 관련 데몬이 하나 이상 실행 중인 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) ps -ef 명령을 통해 NFS 관련 데몬 실행 여부 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "NFS 서비스 상태 확인 실패"

    try:
        # -------------------------------------------------
        # 1) NFS 관련 데몬 패턴 정의 (오탐 방지)
        # -------------------------------------------------
        nfs_pattern = re.compile(r"\b(rpc\.)?(nfsd|statd|mountd|lockd)\b")
        running_daemons = []

        # -------------------------------------------------
        # 2) 프로세스 점검
        # -------------------------------------------------
        content.append("1) NFS 관련 데몬 실행 여부 확인")
        content.append("   [실행 명령]")
        content.append("   ps -ef")
        content.append("")

        with os.popen("ps -ef") as ps_output:
            ps_lines = ps_output.readlines()

        for line in ps_lines:
            match = nfs_pattern.search(line)
            if match and "grep" not in line:
                running_daemons.append(match.group(0))

        running_daemons = sorted(set(running_daemons))

        content.append("   [실행 결과]")
        if running_daemons:
            for d in running_daemons:
                content.append(f"   - {d} 데몬 실행 중")
        else:
            content.append("   - NFS 관련 데몬 실행 내역 없음")

        content.append("")
        content.append("[판단]")

        if running_daemons:
            content.append(
                "   - NFS 서비스 관련 데몬이 실행 중인 것이 확인됨: "
                + ", ".join(running_daemons)
            )
            content.append("   - 현재 시스템에서 NFS 서비스가 활성화된 상태로 판단됨.")
            overall_status = "취약"
            current_value_desc = "NFS 관련 데몬 실행 중 (" + ", ".join(running_daemons) + ")"
        else:
            content.append("   - NFS 서비스 관련 데몬이 실행되고 있지 않음.")
            content.append("   - 현재 시스템에서 NFS 서비스는 비활성화된 상태로 판단됨.")
            overall_status = "양호"
            current_value_desc = "NFS 관련 데몬 미실행"

    except Exception as e:
        content.append("[실행 오류]")
        content.append(f"   - NFS 서비스 점검 중 오류 발생: {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 오류 발생"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- NFS 서비스 관련 데몬이 실행되고 있지 않아 파일 공유 서비스가 비활성화된 상태로 확인됨.")
        content.append("- 가이드 기준에 따라 NFS 서비스 비활성화 상태로서 양호함.")
    elif overall_status == "취약":
        content.append("- NFS 서비스 관련 데몬이 실행 중으로 원격 파일 시스템 노출 위험이 존재함.")
        content.append("- 불필요한 NFS 서비스는 중지하고 필요 시 접근 제어 설정을 강화할 것을 권장함.")
    else:
        content.append("- 자동 점검에 실패하여 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : NFS 서비스 비활성화")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)


# ---------------------------------------------------------
# U-25: NFS 접근 통제 점검
# ---------------------------------------------------------
def check_u25_nfs_access_control():
    """
    [U-25] NFS 접근 통제 점검

    - NFS 서비스 실행 여부 확인
    - 실행 중일 경우 /etc/exports 파일에서 everyone(*) 공유 설정 여부 점검
    - everyone(*) 공유 존재 시 '취약'
    """
    title = "[U-25] NFS 접근 통제 점검"
    content = []

    print("  → [U-25] NFS 접근 통제 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : NFS 서비스 사용 시 접근 통제 설정(/etc/exports) 적절성 점검")
    content.append(
        "점검목적 : NFS 공유 디렉터리에 대해 접근 대상을 제한하지 않을 경우, "
        "비인가자가 파일 시스템에 접근할 수 있으므로 접근 통제 설정 여부를 점검함"
    )
    content.append(
        "보안위협 : everyone(*) 공유가 설정된 경우 인증되지 않은 사용자도 "
        "원격으로 파일 접근 및 정보 탈취가 가능함"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : NFS 미사용 또는 접근 대상이 특정 호스트로 제한된 경우")
    content.append("  - 취약 : NFS 사용 중이며 everyone(*) 공유가 설정된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) NFS 서비스 데몬 실행 여부 확인")
    content.append("  2) /etc/exports 파일에서 everyone(*) 공유 설정 여부 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "NFS 접근 통제 상태 확인 실패"

    try:
        # -------------------------------------------------
        # 1) NFS 데몬 실행 여부 확인
        # -------------------------------------------------
        nfs_pattern = re.compile(r"\b(rpc\.)?(nfsd|statd|mountd|lockd)\b")
        exports_file = "/etc/exports"

        nfs_running = False
        everyone_share = []

        content.append("1) NFS 서비스 실행 여부 확인")
        content.append("   [실행 명령]")
        content.append("   ps -ef")
        content.append("")

        with os.popen("ps -ef") as ps_output:
            for line in ps_output:
                if nfs_pattern.search(line):
                    nfs_running = True
                    break

        if not nfs_running:
            content.append("   - NFS 관련 데몬 실행 내역 없음")
            content.append("")
            content.append("[판단]")
            content.append("   - NFS 서비스를 사용하지 않아 접근 통제 설정이 불필요함.")
            overall_status = "양호"
            current_value_desc = "NFS 서비스 미사용"

        else:
            content.append("   - NFS 서비스 실행 중으로 확인됨")
            content.append("")
            content.append("2) /etc/exports 파일 점검")

            # -------------------------------------------------
            # 2) /etc/exports 파일 점검
            # -------------------------------------------------
            if not os.path.exists(exports_file):
                content.append("   - /etc/exports 파일이 존재하지 않음")
                content.append("")
                content.append("[판단]")
                content.append("   - 접근 통제 설정 파일이 없어 NFS 접근 제어 상태를 확인할 수 없음.")
                overall_status = "취약"
                current_value_desc = "/etc/exports 파일 미존재"

            else:
                content.append(f"   - {exports_file} 파일 존재")
                with open(exports_file, "r", encoding="utf-8", errors="ignore") as f:
                    for line in f:
                        line = line.strip()
                        if not line or line.startswith("#"):
                            continue
                        if re.search(r"\s\*\s|\s\*\(|\(\*\)", line):
                            everyone_share.append(line)

                content.append("")
                content.append("[판단]")
                if everyone_share:
                    content.append("   - everyone(*) 공유 설정이 확인됨.")
                    for share in everyone_share:
                        content.append(f"     · {share}")
                    overall_status = "취약"
                    current_value_desc = "everyone(*) 공유 설정 존재"
                else:
                    content.append("   - everyone(*) 공유 설정이 확인되지 않음.")
                    content.append("   - 접근 대상이 제한된 NFS 공유 구성으로 판단됨.")
                    overall_status = "양호"
                    current_value_desc = "NFS 접근 통제 설정 적용"

    except Exception as e:
        content.append("")
        content.append("[실행 오류]")
        content.append(f"   - NFS 접근 통제 점검 중 오류 발생: {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 오류 발생"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- NFS 서비스 미사용 또는 접근 대상이 제한되어 있어 보안상 양호한 상태임.")
    elif overall_status == "취약":
        content.append("- NFS 접근 통제가 미흡하거나 everyone(*) 공유가 설정되어 보안 취약점이 존재함.")
        content.append("- 공유 대상 호스트를 제한하고 접근 제어 설정을 강화할 필요가 있음.")
    else:
        content.append("- 자동 점검이 불가능하여 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : NFS 접근 대상 제한 설정 (everyone(*) 공유 금지)")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)


# ---------------------------------------------------------
# U-26: automountd 제거
# ---------------------------------------------------------
def check_u26_automountd_service():
    """
    [U-26] automountd 제거 점검

    - ps -ef 명령을 통해 automountd / autofs 데몬 실행 여부 확인
    - 실행 중인 경우 '취약', 미실행 시 '양호'
    """
    title = "[U-26] automountd 제거"
    content = []

    print("  → [U-26] automountd 제거 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : automountd(autofs) 서비스 데몬 실행 여부 점검")
    content.append(
        "점검목적 : automountd 서비스는 원격 파일 시스템을 자동으로 마운트하는 기능을 제공하므로, "
        "불필요하게 활성화된 경우 비인가 접근 및 파일 시스템 오용 위험이 존재하여 사용 여부를 점검함"
    )
    content.append(
        "보안위협 : automountd 서비스가 활성화된 경우 공격자가 자동 마운트 기능을 악용하여 "
        "원격 자원 접근 및 권한 상승을 시도할 수 있음"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : automountd(autofs) 관련 데몬이 실행되고 있지 않은 경우")
    content.append("  - 취약 : automountd 또는 autofs 데몬이 하나 이상 실행 중인 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) ps -ef 명령을 통해 automountd / autofs 데몬 실행 여부 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "automountd 서비스 상태 확인 실패"

    try:
        # -------------------------------------------------
        # 1) automountd / autofs 프로세스 점검
        # -------------------------------------------------
        cmd = "ps -ef | egrep '/automountd|/autofs' | grep -v grep"
        automount_procs = []

        content.append("1) automountd(autofs) 데몬 실행 여부 확인")
        content.append("   [실행 명령]")
        content.append(f"   {cmd}")
        content.append("")

        with os.popen(cmd) as ps_output:
            lines = ps_output.readlines()

        for line in lines:
            automount_procs.append(line.strip())

        content.append("   [실행 결과]")
        if automount_procs:
            for p in automount_procs:
                content.append(f"   {p}")
        else:
            content.append("   (출력 없음)")

        content.append("")
        content.append("[판단]")

        if automount_procs:
            content.append("   - automountd(autofs) 관련 데몬이 실행 중인 것으로 확인됨.")
            overall_status = "취약"
            current_value_desc = "automountd(autofs) 데몬 실행 중"
        else:
            content.append("   - automountd(autofs) 관련 데몬 실행 내역이 확인되지 않음.")
            content.append("   - 현재 시스템에서 automountd 서비스는 비활성화된 상태로 판단됨.")
            overall_status = "양호"
            current_value_desc = "automountd(autofs) 데몬 미실행"

    except Exception as e:
        content.append("")
        content.append("[실행 오류]")
        content.append(f"   - automountd 점검 중 오류 발생: {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 오류 발생"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- automountd(autofs) 서비스가 비활성화되어 있어 자동 마운트로 인한 보안 위협이 없음.")
        content.append("- 가이드 기준에 따라 automountd 제거 또는 비활성화 상태로서 양호함.")
    elif overall_status == "취약":
        content.append("- automountd(autofs) 서비스가 활성화된 상태로 자동 마운트 기능 악용 위험이 존재함.")
        content.append("- 불필요한 경우 서비스 중지 또는 패키지 제거를 권장함.")
    else:
        content.append("- 자동 점검이 불가능하여 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : automountd(autofs) 서비스 비활성화 또는 제거")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)



# ---------------------------------------------------------
# U-27: RPC 서비스 확인 (systemd 기준)
# ---------------------------------------------------------
def check_u27_rpc_service():
    """
    [U-27] RPC 서비스 확인 (systemd 기준)

    - systemctl is-active 명령을 통해 RPC 관련 서비스 활성 여부 점검
    - 하나라도 활성화되어 있으면 '취약', 모두 비활성화 시 '양호'
    """
    title = "[U-27] RPC 서비스 확인"
    content = []

    print("  → [U-27] RPC 서비스 확인 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : RPC(Remote Procedure Call) 관련 서비스 활성화 여부 점검")
    content.append(
        "점검목적 : RPC 서비스는 네트워크를 통한 원격 호출 기능을 제공하여 "
        "불필요하게 활성화될 경우 외부 공격 표면이 증가하므로 사용 여부를 점검함"
    )
    content.append(
        "보안위협 : 불필요한 RPC 서비스가 활성화된 경우 취약한 RPC 인터페이스를 "
        "통해 서비스 거부(DoS), 정보 노출 및 권한 상승 공격이 발생할 수 있음"
    )
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 불필요한 RPC 관련 서비스가 모두 비활성화된 경우")
    content.append("  - 취약 : 하나 이상의 RPC 관련 서비스가 활성화된 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) systemctl is-active 명령을 사용하여 RPC 서비스 상태 확인")
    content.append("")
    content.append("<판단근거>")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "RPC 서비스 상태 확인 실패"

    # 점검 대상 RPC 서비스 목록
    rpc_services = [
        "rpcbind",
        "nfs-server",
        "rpc-statd",
        "rpc-rquotad",
        "rpc-idmapd",
        "rpc-gssd"
    ]

    try:
        active_rpc_services = []

        # -------------------------------------------------
        # 1) RPC 서비스 활성 여부 점검
        # -------------------------------------------------
        content.append("1) RPC 관련 서비스 활성화 여부 확인")
        content.append("   [실행 명령]")
        content.append("   systemctl is-active <service>")
        content.append("")

        for svc in rpc_services:
            cmd = f"systemctl is-active {svc} 2>/dev/null"
            with os.popen(cmd) as ps_output:
                status = ps_output.read().strip()

            content.append(f"   {svc} : {status}")

            if status == "active":
                active_rpc_services.append(svc)

        content.append("")
        content.append("[판단]")

        if active_rpc_services:
            content.append("   - 불필요한 RPC 서비스가 활성화되어 있음.")
            content.append("   - 활성화된 RPC 서비스 목록:")
            for svc in active_rpc_services:
                content.append(f"     · {svc}")

            overall_status = "취약"
            current_value_desc = "활성 RPC 서비스 존재"

        else:
            content.append("   - 점검 대상 RPC 서비스가 모두 비활성화되어 있음.")
            content.append("   - RPC 서비스로 인한 보안 위협이 없는 상태로 판단됨.")

            overall_status = "양호"
            current_value_desc = "모든 RPC 서비스 비활성화"

    except Exception as e:
        content.append("")
        content.append("[실행 오류]")
        content.append(f"   - RPC 서비스 점검 중 오류 발생: {e}")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "점검 중 오류 발생"

    # -------------------------------------------------
    # 종합 판단
    # -------------------------------------------------
    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("- 불필요한 RPC 서비스가 비활성화되어 있어 외부 공격 노출 위험이 낮음.")
        content.append("- 가이드 기준에 부합하여 양호한 상태로 판단됨.")
    elif overall_status == "취약":
        content.append("- 불필요한 RPC 서비스가 활성화되어 외부 공격에 노출될 가능성이 존재함.")
        content.append("- 사용하지 않는 RPC 서비스에 대한 중지 및 비활성화가 필요함.")
    else:
        content.append("- 자동 점검이 불가능하여 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : 불필요한 RPC 서비스 비활성화")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)



# ---------------------------------------------------------
# U-28 : NIS, NIS+ 점검
# ---------------------------------------------------------
def check_u28_nis_service():
    """
    [U-28] NIS, NIS+ 점검

    - ps -ef | egrep "ypserv|ypbind|ypxfrd|rpc.yppasswdd|rpc.ypupdated" | grep -v egrep
      명령을 실행해 NIS 관련 데몬 프로세스 구동 여부를 확인
    - NIS 관련 프로세스가 하나라도 있으면 '취약'
    - 아무 것도 없으면 '양호'
    """
    title = "[U-28] NIS, NIS+ 점검"
    content = []

    print("  → [U-28] NIS, NIS+ 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append("[U-28] NIS, NIS+ 점검")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 안전하지 않은 NIS(Network Information Service) 서비스 비활성화 여부 및 필요 시 NIS+ 사용 여부 점검")
    content.append("점검목적 : 보안상 취약한 NIS 서비스를 사용하지 않도록 하고, 반드시 필요할 경우 보다 보안이 강화된 NIS+ 사용을 통해")
    content.append("          계정/패스워드 등 중요 정보의 유출 및 권한 탈취 위험을 최소화하기 위함")
    content.append("보안위협 : 보안상 취약한 서비스인 NIS를 사용하는 경우 비인가자가 타시스템의 root 권한 획득이 가능하므로")
    content.append("           사용하지 않는 것이 가장 바람직하나, 만약 NIS를 사용해야 하는 경우 사용자 정보보안에 많은 문제점을 내포하고 있는")
    content.append("           NIS보다 NIS+를 사용하는 것을 권장함")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : NIS 관련 서비스(ypserv, ypbind 등)가 비활성화 되어 있거나, 꼭 필요한 경우 NIS+를 사용하는 경우")
    content.append("  - 취약 : NIS 서비스가 활성화(데몬 프로세스 구동)되어 있는 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) NIS 관련 서비스 데몬 구동 여부 확인")
    content.append('     - ps -ef | egrep "ypserv|ypbind|ypxfrd|rpc.yppasswdd|rpc.ypupdated" | grep -v egrep')
    content.append("")
    content.append("     ※ 점검 대상 데몬")
    content.append("        · ypserv        : NIS 서버 데몬")
    content.append("        · ypbind        : NIS 클라이언트(바인드) 데몬")
    content.append("        · ypxfrd        : NIS 맵 전송 데몬")
    content.append("        · rpc.yppasswdd : NIS 패스워드 변경 데몬")
    content.append("        · rpc.ypupdated : NIS 맵 업데이트 관련 데몬")
    content.append("")
    content.append("<판단근거>")
    content.append("1) NIS 관련 서비스 데몬 구동 여부 확인")
    content.append("")
    content.append("   [실행 명령]")
    cmd = r'ps -ef | egrep "ypserv|ypbind|ypxfrd|rpc.yppasswdd|rpc.ypupdated" | grep -v egrep'
    content.append(f"   {cmd}")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "NIS 관련 데몬 프로세스 상태를 확인하지 못함 (스크립트 실행 오류)"

    try:
        result = subprocess.run(
            cmd,
            shell=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        stdout = (result.stdout or "").strip()
        stderr = (result.stderr or "").strip()

        content.append("   [실행 결과]")
        if stdout:
            for line in stdout.splitlines():
                content.append(f"   {line}")
        else:
            content.append("   (출력 없음)")

        if stderr:
            content.append("")
            content.append("   [stderr 출력]")
            for line in stderr.splitlines():
                content.append(f"   {line}")

        content.append("")

        if stdout:
            # 취약
            content.append("   [판단]")
            content.append("   - ps 명령 결과, ypserv/ypbind/ypxfrd/rpc.yppasswdd/rpc.ypupdated 중")
            content.append("     하나 이상의 NIS 관련 데몬 프로세스가 조회되었음.")
            content.append("   - 따라서 이 서버는 NIS 서비스를 사용 중인 것으로 판단됨.")
            overall_status = "취약"
            current_value_desc = "NIS 관련 데몬 프로세스 구동 중 (NIS 서비스 사용 상태)"
        else:
            # 양호
            content.append("   [판단]")
            content.append("   - 위 명령 실행 결과, ypserv, ypbind, ypxfrd, rpc.yppasswdd, rpc.ypupdated 등")
            content.append("     NIS 관련 데몬 프로세스는 조회되지 않았으며, 검색에 사용된 grep 프로세스만 출력되었거나")
            content.append("     아무 출력도 없는 상태로 확인됨.")
            content.append("   - 현재 시스템에서 NIS 관련 데몬 프로세스는 구동 중이지 않은 것으로 판단되며,")
            content.append("     이 서버는 NIS 서비스를 사용하지 않는 상태로 볼 수 있음.")
            overall_status = "양호"
            current_value_desc = "NIS 관련 데몬 프로세스 미구동 (NIS 서비스 미사용 상태)"

    except Exception as e:
        content.append("   [실행 오류]")
        content.append(f"   - ps/egrep 명령 실행 중 예외 발생: {e}")
        content.append("")
        content.append("   [판단]")
        content.append("   - 스크립트에서 NIS 관련 데몬 프로세스를 자동으로 확인하는 데 실패하였으므로,")
        content.append("     실제 환경에서 수동으로 NIS 서비스 사용 여부를 확인할 필요가 있음.")
        overall_status = "참고(수동 점검 필요)"
        current_value_desc = "NIS 관련 데몬 프로세스 상태를 자동으로 확인하지 못함 (수동 점검 필요)"

    content.append("")
    content.append("[종합 판단]")
    if overall_status == "양호":
        content.append("")
        content.append("- NIS 관련 데몬 프로세스(ypserv, ypbind, ypxfrd, rpc.yppasswdd, rpc.ypupdated 등)가")
        content.append("  ps -ef 명령 결과에서 확인되지 않아, 현재 이 서버는 NIS 서비스를 사용하지 않는 것으로 판단됨.")
        content.append("- NIS를 사용 중이지 않은 경우, NIS 관련 패키지가 설치되어 있지 않거나,")
        content.append("  설치되어 있더라도 서비스 수준에서 사용 중이지 않은 구성으로 볼 수 있음.")
        content.append("- 가이드 기준(양호 : NIS 서비스 비활성화 또는 필요 시 NIS+ 사용 / 취약 : NIS 서비스 활성화)에 따라,")
        content.append("  본 서버는 NIS 서비스를 사용하지 않는 환경으로서 '양호' 판단 기준에 해당함.")
    elif overall_status == "취약":
        content.append("")
        content.append("- ps 명령 결과, NIS 관련 데몬이 하나 이상 구동 중인 것으로 확인되어")
        content.append("  현재 이 서버는 NIS 서비스를 사용 중인 상태로 판단됨.")
        content.append("- 보안상 취약한 NIS 서비스를 사용하는 경우, 계정/패스워드 정보 유출 및 타 시스템 root 권한 탈취 등")
        content.append("  심각한 보안 위협이 존재하므로, 가급적 사용을 중지하고 대체 기술(NIS+, LDAP 등)을 검토하는 것이 바람직함.")
        content.append("- 가이드 기준(양호 : NIS 서비스 비활성화 또는 필요 시 NIS+ 사용 / 취약 : NIS 서비스 활성화)에 따라,")
        content.append("  본 서버는 NIS 서비스 활성화 상태로서 '취약' 판단 기준에 해당함.")
    else:
        content.append("")
        content.append("- 스크립트에서 NIS 관련 데몬 프로세스를 자동으로 확인하지 못해,")
        content.append("  실제 NIS 서비스 사용 여부를 명확히 판단하기 어려운 상태임.")
        content.append("- ps -ef, systemctl status 등 명령을 사용하여 수동으로 NIS 관련 서비스 구동 여부를 재확인할 필요가 있음.")

    content.append("")
    content.append("⇒ 권장값 : NIS 서비스를 사용하지 않거나, 불가피하게 사용할 경우 보다 안전한 NIS+ 사용")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장 (level 인자 없이 호출)
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)

# ---------------------------------------------------------
# U-29 : tftp, talk 서비스 비활성화
# ---------------------------------------------------------
def check_u29_tftp_talk_service():
    """
    [U-29] tftp, talk 서비스 비활성화 점검

    - ps -ef | egrep 'in.tftpd|tftpd|tftp-hpa|atftpd|talkd|ntalkd' | grep -v egrep
      : 실행 중인 tftp/talk 관련 데몬 확인
    - systemctl list-unit-files | egrep 'tftp|talk|ntalk'
      : 등록된 서비스(unit 파일) 확인
    - dpkg -l | egrep 'tftp|tftpd|talk'
      : 관련 패키지 설치 여부 확인

    ※ 현재 기준 :
       세 명령 중 하나라도 관련 항목이 나오면 "취약",
       모두 아무 출력이 없으면 "양호" 로 판단.
    """
   

    title = "[U-29] tftp, talk 서비스 비활성화"
    content = []
    print("  → [U-29] tftp, talk 서비스 비활성화 점검 중...")

    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append("[U-29] 서비스 관리 > 3.11 tftp, talk 서비스 비활성화")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : tftp, talk 등의 서비스를 사용하지 않거나 취약점이 발표된 서비스의 활성화 여부 점검")
    content.append("점검목적 : 안전하지 않거나 불필요한 서비스를 제거함으로써 시스템 보안성 및 리소스의 효율적 운용")
    content.append("보안위협 : 사용하지 않는 서비스나 취약점이 발표된 서비스를 운용할 경우, 원격 공격 시도가 가능해지고")
    content.append("           tftp를 통한 임의 파일 전송, talk/ntalk를 통한 불필요한 세션 생성 등 보안 위험이 증가함")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : tftp, talk, ntalk 서비스가 비활성화 되어 있는 경우")
    content.append("  - 취약 : tftp, talk, ntalk 서비스가 활성화 되어 있는 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) 불필요한 서비스 데몬 확인")
    content.append('     - ps -ef | egrep "in.tftpd|tftpd|tftp-hpa|atftpd|talkd|ntalkd" | grep -v egrep')
    content.append("")
    content.append("     ※ 점검 대상 서비스")
    content.append("        · tftp(69)  : 구조가 단순한 파일 전송 프로토콜. 인증 절차가 없어 보안에 취약하며,")
    content.append("                      원격 부팅 파일, 설치 프로세스 시작용 초기 데이터 호출 등에 사용됨")
    content.append("        · talk(517) : 사용자가 원격 시스템에 로그인한 다른 사용자와 대화 세션을 시작할 수 있는 서비스")
    content.append("        · ntalk(518): 서로 다른 시스템 간 채팅을 가능하게 하는 서비스")
    content.append("")
    content.append("  2) systemd 기반 서비스(unit 파일) 존재 여부 확인")
    content.append("     - systemctl list-unit-files | egrep 'tftp|talk|ntalk'")
    content.append("")
    content.append("  3) 관련 패키지 설치 여부 확인")
    content.append("     - dpkg -l | egrep 'tftp|tftpd|talk'")
    content.append("")
    content.append("<판단근거>")
    content.append("1) 점검 대상 서비스 구동/설치/등록 여부 확인")
    content.append("")

    overall_status = "참고(수동 점검 필요)"
    current_value_desc = "tftp/talk 관련 서비스 상태를 자동으로 확인하지 못함 (스크립트 실행 오류 가능성)"

    # ------------------------------
    # (1) 프로세스 확인 (ps -ef)
    # ------------------------------
    cmd_ps = r"ps -ef | egrep 'in.tftpd|tftpd|tftp-hpa|atftpd|talkd|ntalkd' | grep -v egrep"
    content.append("   [실행 명령 1] (프로세스 확인)")
    content.append(f"   {cmd_ps}")
    ps_stdout = ""
    ps_stderr = ""

    try:
        r1 = subprocess.run(
            cmd_ps,
            shell=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        ps_stdout = (r1.stdout or "").strip()
        ps_stderr = (r1.stderr or "").strip()

        content.append("   [실행 결과 1]")
        if ps_stdout:
            for line in ps_stdout.splitlines():
                content.append(f"   {line}")
        else:
            content.append("   (출력 없음)")

        if ps_stderr:
            content.append("")
            content.append("   [stderr 출력 1]")
            for line in ps_stderr.splitlines():
                content.append(f"   {line}")
        content.append("")
    except Exception as e:
        content.append("   [실행 오류 1]")
        content.append(f"   - ps/egrep 명령 실행 중 예외 발생: {e}")
        content.append("")

    # ------------------------------
    # (2) systemd unit 파일 확인
    # ------------------------------
    cmd_systemd = r"systemctl list-unit-files | egrep 'tftp|talk|ntalk'"
    content.append("   [실행 명령 2] (systemd unit 파일 확인)")
    content.append(f"   {cmd_systemd}")
    systemd_stdout = ""
    systemd_stderr = ""

    try:
        r2 = subprocess.run(
            cmd_systemd,
            shell=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        systemd_stdout = (r2.stdout or "").strip()
        systemd_stderr = (r2.stderr or "").strip()

        content.append("   [실행 결과 2]")
        if systemd_stdout:
            for line in systemd_stdout.splitlines():
                content.append(f"   {line}")
        else:
            content.append("   (출력 없음)")

        if systemd_stderr:
            content.append("")
            content.append("   [stderr 출력 2]")
            for line in systemd_stderr.splitlines():
                content.append(f"   {line}")
        content.append("")
    except Exception as e:
        content.append("   [실행 오류 2]")
        content.append(f"   - systemctl 명령 실행 중 예외 발생: {e}")
        content.append("")

    # ------------------------------
    # (3) 패키지 설치 여부 확인
    # ------------------------------
    cmd_pkg = r"dpkg -l | egrep 'tftp|tftpd|talk'"
    content.append("   [실행 명령 3] (패키지 설치 여부 확인)")
    content.append(f"   {cmd_pkg}")
    pkg_stdout = ""
    pkg_stderr = ""

    try:
        r3 = subprocess.run(
            cmd_pkg,
            shell=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        pkg_stdout = (r3.stdout or "").strip()
        pkg_stderr = (r3.stderr or "").strip()

        content.append("   [실행 결과 3]")
        if pkg_stdout:
            for line in pkg_stdout.splitlines():
                content.append(f"   {line}")
        else:
            content.append("   (출력 없음)")

        if pkg_stderr:
            content.append("")
            content.append("   [stderr 출력 3]")
            for line in pkg_stderr.splitlines():
                content.append(f"   {line}")
        content.append("")
    except Exception as e:
        content.append("   [실행 오류 3]")
        content.append(f"   - dpkg 명령 실행 중 예외 발생: {e}")
        content.append("")

    # -------------------------------------------------
    # 2) 상태 판별 로직
    #    - 세 개의 명령 결과 중 하나라도 출력이 있으면 "취약"
    #    - 모두 출력이 없으면 "양호"
    # -------------------------------------------------
    any_output = bool(ps_stdout or systemd_stdout or pkg_stdout)

    content.append("   [판단]")
    if any_output:
        # tftp/talk 관련 항목이 하나라도 발견됨 -> 취약
        content.append("   - 위 세 가지 명령(ps, systemctl, dpkg) 중 하나 이상에서")
        content.append("     tftp/talk/ntalk 관련 프로세스, 서비스(unit), 또는 패키지 정보가 조회되었음.")
        content.append("   - 이는 tftp, talk 계열 서비스가 설치/등록/사용 중일 가능성이 있음을 의미하며,")
        content.append("     가이드 상 불필요하거나 보안상 취약한 서비스로 분류되므로 '취약'으로 판단함.")
        overall_status = "취약"
        current_value_desc = "tftp/talk 관련 프로세스 또는 서비스/패키지가 존재 (서비스 사용/설치 상태)"
    else:
        # 아무 것도 안 나옴 -> 양호
        content.append("   - ps -ef, systemctl list-unit-files, dpkg -l 결과에서")
        content.append("     tftp/talk/ntalk 관련 프로세스, 서비스(unit), 패키지가 조회되지 않음.")
        content.append("   - 현재 시스템에서 tftp, talk, ntalk 서비스는 사용하지 않는 것으로 판단됨.")
        overall_status = "양호"
        current_value_desc = "tftp/talk 관련 프로세스 및 서비스/패키지 미존재 (서비스 미사용 상태)"

    content.append("")
    content.append("[종합 판단]")

    if overall_status == "양호":
        content.append("")
        content.append("- tftp, talk, ntalk 서비스 관련 데몬 프로세스 및 서비스(unit), 패키지가")
        content.append("  점검 명령(ps/systemctl/dpkg) 결과에서 확인되지 않아,")
        content.append("  현재 이 서버는 tftp, talk 서비스를 사용하지 않는 것으로 판단됨.")
        content.append("- tftp/talk 계열 서비스를 사용하지 않는 경우, 관련 패키지가 설치되어 있지 않거나,")
        content.append("  설치되어 있더라도 비활성화되어 실제 서비스로 동작하지 않는 상태로 볼 수 있음.")
        content.append("- 가이드 기준(양호 : tftp, talk, ntalk 서비스 비활성화 / 취약 : 해당 서비스 활성화)에 따라,")
        content.append("  본 서버는 tftp, talk 서비스를 사용하지 않는 환경으로서 '양호' 판단 기준에 해당함.")
    elif overall_status == "취약":
        content.append("")
        content.append("- 점검 결과, tftp/talk/ntalk 관련 항목이 하나 이상 확인되어,")
        content.append("  현재 이 서버는 tftp, talk 계열 서비스를 설치 또는 사용 중인 것으로 판단됨.")
        content.append("- tftp는 인증 절차가 없는 단순 파일 전송 프로토콜로, 악의적인 파일 업로드/다운로드에 악용될 수 있으며,")
        content.append("  talk/ntalk는 불필요한 대화 채널/세션을 제공하여 공격 표면을 넓히는 요인이 될 수 있음.")
        content.append("- 따라서 해당 서비스가 업무상 필수적이지 않다면 비활성화 및 패키지 제거를 권고하며,")
        content.append("  가이드 기준에 따라 본 서버는 '취약' 상태로 판단함.")
    else:
        content.append("")
        content.append("- 일부 명령 실행 오류 등으로 인해 tftp/talk 관련 서비스 상태를 완전히 자동 판단하지 못했음.")
        content.append("- ps -ef, systemctl status, systemctl list-unit-files, dpkg -l 등을 이용하여")
        content.append("  실제로 tftp, talk, ntalk 관련 서비스가 구동 중인지 수동 점검이 필요함.")

    content.append("")
    content.append("⇒ 권장값 : tftp, talk, ntalk 서비스를 비활성화하고, 불필요한 경우 패키지 제거")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )

    return title, "\n".join(content)

# ---------------------------------------------------------
# U-30 : Sendmail 버전 점검 (ps -ef | grep sendmail 기준)
# ---------------------------------------------------------
def check_u30_sendmail_version_usage():
    """
    [U-30] Sendmail 버전 점검

    - 취약한 버전의 Sendmail 서비스 이용 여부를 점검하는 항목이지만,
      본 스크립트에서는 우선적으로 "Sendmail 서비스 사용 여부"를
      ps -ef | grep sendmail 결과로 판단한다.
    - sendmail 데몬이 전혀 구동 중이 아니면: 취약한 버전 사용 가능성이 없으므로 '양호'
    - sendmail 데몬이 하나라도 구동 중이면:
      버전/패치 상태를 추가로 확인해야 하므로 보수적으로 '취약'으로 분류한다.
    """
  

    title = "[U-30] Sendmail 버전 점검"
    content = []
    print("  → [U-30] Sendmail 버전 점검 중...")

    # -----------------------------------------------------
    # 0. 제목/설명 블록
    # -----------------------------------------------------
    content.append("[U-30] Sendmail 버전 점검")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 취약한 버전의 Sendmail 서비스 이용 여부 점검")
    content.append("점검목적 : Sendmail 서비스 사용 목적을 검토하고, 취약점이 없는 버전으로 운용하여")
    content.append("          메일 서비스로 인한 시스템 권한 탈취 및 정보 유출 위험을 최소화하기 위함")
    content.append("보안위협 : 취약한 Sendmail 버전의 경우 버퍼 오버플로우(Buffer Overflow) 등 취약점을 통해")
    content.append("           공격자가 시스템 권한을 획득하거나 메일 내용 등 주요 정보가 유출될 가능성이 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : Sendmail 서비스가 구동 중이지 않거나, 최신/안전한 버전 사용이 확인된 경우")
    content.append("  - 취약 : Sendmail 서비스가 구동 중이며, 최신 버전 사용 및 패치 상태가 확인되지 않은 경우")
    content.append("")
    content.append("※ 본 스크립트에서는 자동화 한계로 인해 sendmail 서비스 구동 여부만 판단하며,")
    content.append("   서비스가 구동 중인 경우에는 보수적으로 '취약'으로 분류함 (버전/패치 상태는 수동 점검 필요).")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) Sendmail 서비스 실행 여부 점검")
    content.append("     - ps -ef | grep sendmail")
    content.append("")

    # -----------------------------------------------------
    # 1) ps -ef | grep sendmail 실행 및 결과 수집
    # -----------------------------------------------------
    content.append("<판단근거>")
    content.append("1) Sendmail 서비스 실행 여부 확인")
    content.append("")
    content.append("   [실행 명령]")
    content.append("   ps -ef | grep sendmail")
    content.append("")

    sendmail_procs = []
    ps_error = None

    try:
        result = subprocess.run(
            ["ps", "-ef"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
        )
        if result.stderr:
            ps_error = result.stderr.strip()

        for line in result.stdout.splitlines():
            # 'sendmail' 이 포함된 라인 중, grep 자체는 제외
            if "sendmail" in line and "grep sendmail" not in line:
                sendmail_procs.append(line.rstrip())

    except Exception as e:
        ps_error = str(e)

    if ps_error:
        # ps 명령 자체를 실패한 경우 → 자동 판단 불가, 수동 점검 필요
        content.append("   [실행 결과]")
        content.append(f"   - ps -ef 실행 중 예외 발생 또는 오류 출력: {ps_error}")
        content.append("")
        content.append("   [판단]")
        content.append("   - 프로세스 목록(ps -ef)을 정상적으로 확인하지 못해,")
        content.append("     Sendmail 서비스 구동 여부를 자동으로 판단할 수 없음.")
        content.append("")
        content.append("⇒ 권장값 : Sendmail 서비스를 사용하지 않거나, 불가피하게 사용할 경우 최신 버전 및 패치 상태 유지")
        content.append("   현재값 : ps 명령 오류로 인해 Sendmail 서비스 구동 여부 확인 불가")
        content.append("")
        content.append("[최종 판단] 참고(수동 점검 필요)")

        overall_status = "참고(수동 점검 필요)"
        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # -----------------------------------------------------
    # 2) ps 결과에 따른 분기
    # -----------------------------------------------------
    content.append("   [실행 결과]")
    if sendmail_procs:
        for line in sendmail_procs:
            content.append(f"   {line}")
    else:
        content.append("   (sendmail 관련 데몬 프로세스가 조회되지 않았으며,")
        content.append("    grep sendmail 명령 자체만 출력되었거나, 해당 문자열이 전혀 없음)")
    content.append("")

    # ---------------------------
    # 2-1) Sendmail 미사용 (양호)
    # ---------------------------
    if not sendmail_procs:
        content.append("   [판단]")
        content.append("   - ps -ef | grep sendmail 결과, sendmail 데몬 프로세스가 확인되지 않음.")
        content.append("   - 현재 이 서버는 Sendmail 서비스를 사용하지 않는 상태로 판단됨.")
        content.append("")
        content.append("[종합 판단]")
        content.append(" - Sendmail 서비스가 구동 중이지 않으므로, 취약한 버전의 Sendmail로 인한")
        content.append("   버퍼 오버플로우 공격 및 정보 유출 위험은 존재하지 않는 상태로 판단됨.")
        content.append(" - 가이드 기준(양호 : 취약한 Sendmail 버전 미사용 / 취약 : 취약 버전 Sendmail 사용)에 따라,")
        content.append("   본 서버는 Sendmail 서비스를 사용하지 않는 환경으로서 '양호' 판단 기준에 해당함.")
        content.append("")
        content.append("⇒ 권장값 : Sendmail 서비스를 사용하지 않거나, 불가피하게 사용할 경우 최신 버전 및 패치 상태 유지")
        content.append("   현재값 : ps -ef 기준 Sendmail 데몬 미구동 (Sendmail 서비스 미사용 상태)")
        content.append("")
        content.append("[최종 판단] 양호")

        overall_status = "양호"
        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # ---------------------------
    # 2-2) Sendmail 사용 중 (취약)
    # ---------------------------
    content.append("   [판단]")
    content.append("   - ps -ef | grep sendmail 결과, sendmail 데몬 프로세스가 실제로 구동 중인 것으로 확인됨.")
    content.append("   - Sendmail은 과거 버전들에서 다수의 보안 취약점이 보고된 서비스이므로,")
    content.append("     버전 문자열 및 패치 적용 여부를 주기적으로 확인해야 함.")
    content.append("   - 본 자동 점검 스크립트는 버전 정보를 직접 확인하지 않으므로,")
    content.append("     Sendmail 서비스 구동 자체를 잠정적인 보안 위험 요소로 간주하여 보수적으로 '취약'으로 분류함.")
    content.append("")
    content.append("[종합 판단]")
    content.append(" - 현재 이 서버에서는 Sendmail 서비스가 구동 중이며,")
    content.append("   자동 점검 단계에서는 버전/패치 상태를 확인하지 못함.")
    content.append(" - 취약점이 보고된 버전을 사용 중일 가능성을 배제할 수 없으므로,")
    content.append("   추가적인 버전 확인 및 패치 적용 여부 점검이 필요함.")
    content.append("")
    content.append("⇒ 권장값 :")
    content.append("   · Sendmail 서비스를 사용하지 않을 경우 : 서비스 중지 및 부팅 시 자동 기동되지 않도록 설정")
    content.append("   · 반드시 사용해야 할 경우 : 최신 버전 사용 여부 및 보안 패치 적용 내역을 주기적으로 점검")
    content.append("   현재값 : ps -ef 기준 Sendmail 데몬 구동 중 (버전/패치 상태는 추가 수동 점검 필요)")
    content.append("")
    content.append("[최종 판단] 취약")

    overall_status = "취약"
    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-31 : 스팸 메일 릴레이 제한
# ---------------------------------------------------------
def check_u31_smtp_relay_restriction():
    """
    [U-31] 스팸 메일 릴레이 제한 점검

    - ps -ef | grep sendmail | grep -v "grep" 결과를 기반으로
      Sendmail 기반 SMTP 서비스 사용 여부를 확인
    - Sendmail 프로세스가 없으면: SMTP 미사용 → 스팸 릴레이 악용 가능성 낮음 → '양호'
    - Sendmail 프로세스가 있다면:
      이 스크립트에서는 보수적으로 '취약' 또는 '수동 점검 필요'로 처리할 수 있으나,
      현재 버전에서는 서비스 미사용 여부 확인에 집중하여
      미사용 시 '양호', 사용 시 '취약'으로 간단히 판단
    """
    title = "[U-31] 스팸 메일 릴레이 제한"
    content = []
    print("  → [U-31] 스팸 메일 릴레이 제한 점검 중...")

    # -----------------------------------------------------
    # 0. 설명 블록
    # -----------------------------------------------------
    content.append("[U-31] 스팸 메일 릴레이 제한")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : SMTP 서버(Sendmail)의 스팸 메일 릴레이(relay) 제한 설정 여부 점검")
    content.append("점검목적 : SMTP 서버가 오픈 릴레이(Open Relay)로 악용되는 것을 방지하여")
    content.append("          스팸 메일 발송, 서버 과부하, 블랙리스트 등록 등의 보안 사고를 예방하기 위함")
    content.append("보안위협 :")
    content.append("  - SMTP 서버의 릴레이 기능을 제한하지 않을 경우, 외부 공격자가 해당 서버를")
    content.append("    스팸 메일 중계 서버(오픈 릴레이)로 악용할 수 있음")
    content.append("  - 이 경우 서버 자원 과부하, 네트워크 트래픽 증가, 발신 IP/도메인의 블랙리스트 등록 등")
    content.append("    서비스 운영에 심각한 장애를 초래할 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : SMTP 서비스를 사용하지 않거나, 사용 시 릴레이 제한이 적절히 설정되어 있는 경우")
    content.append("  - 취약 : SMTP 서비스를 사용하며 릴레이 제한이 설정되어 있지 않은 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) Sendmail 서비스(SMTP) 구동 여부 확인")
    content.append('     - ps -ef | grep sendmail | grep -v "grep"')
    content.append("")
    content.append("  2) (참고) Sendmail을 사용하는 환경에서 릴레이 제한 설정 확인 예시")
    content.append('     - cat /etc/mail/sendmail.cf | grep "R$*" | grep "Relaying denied"')
    content.append('       · R$* $#error $@ 5.7.1 $: "550 Relaying denied"')
    content.append("         와 같은 규칙이 존재하는 경우, 릴레이 요청을 에러(550 Relaying denied)로 차단하는 설정으로 해석할 수 있음")
    content.append("")

    # -----------------------------------------------------
    # 1. Sendmail 프로세스 구동 여부 확인
    # -----------------------------------------------------
    content.append("<판단근거>")
    content.append("1) SMTP(Sendmail) 서비스 구동 여부 확인")
    content.append("")
    content.append("   [실행 명령]")
    content.append('   ps -ef | grep sendmail | grep -v "grep"')

    sendmail_running = False
    ps_output = ""

    try:
        result = subprocess.run(
            ["ps", "-ef"],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        ps_output = result.stdout or ""
    except Exception as e:
        ps_output = f"(ps 명령 실행 중 예외 발생: {e})"

    # ps 출력 그대로 몇 줄만 남겨둔다 (너무 길어지면 잘라서)
    ps_lines = ps_output.splitlines()
    show_lines = ps_lines[:20]  # 최대 20줄 정도만
    if show_lines:
        content.append("")
        content.append("   [실행 결과 일부]")
        for line in show_lines:
            content.append(f"   {line}")
    else:
        content.append("")
        content.append("   [실행 결과]")
        content.append("   (ps -ef 결과가 비어 있거나 읽어오지 못했음)")

    # sendmail 프로세스 존재 여부 판별
    for line in ps_lines:
        if "sendmail" in line and "grep" not in line:
            sendmail_running = True
            break

    content.append("")

    # -----------------------------------------------------
    # 2. 최종 판단 (서비스 미사용 / 사용 여부 기준)
    # -----------------------------------------------------
    content.append("[종합 판단]")

    if not sendmail_running:
        # Sendmail 미사용 → 이 항목 관점에서 양호
        content.append("")
        content.append("- ps -ef 명령어 결과를 통해 Sendmail 관련 데몬 프로세스가 조회되지 않아,")
        content.append("  현재 이 서버는 Sendmail 기반 SMTP 서비스를 사용하지 않는 것으로 판단됨.")
        content.append("- SMTP 서비스를 사용하지 않는 경우, 스팸 메일 릴레이(Open Relay)로 악용될 여지가 매우 낮으며,")
        content.append("  본 항목의 보안 위협(스팸 릴레이 악용, 서버 과부하, 블랙리스트 등록 등)과 직접적인 연관성이 낮음.")
        content.append("- 가이드 기준(양호 : SMTP 서비스를 사용하지 않거나, 사용 시 릴레이 제한 설정 /")
        content.append("               취약 : 릴레이 제한 없이 SMTP 서비스 사용)에 따라,")
        content.append('  본 서버는 SMTP(Sendmail) 서비스를 사용하지 않는 환경으로서 "양호" 판단 기준에 해당함.')
        content.append("")
        content.append("⇒ 권장값 : SMTP(Sendmail) 서비스를 사용하지 않거나, 사용할 경우 릴레이 제한(오픈 릴레이 방지) 설정을 적용할 것")
        content.append("   현재값 : Sendmail 관련 데몬 프로세스 미구동 (SMTP 서비스 미사용 상태로 판단됨)")
        content.append("")
        content.append("[최종 판단] 양호")
        overall_status = "양호"
    else:
        # Sendmail 사용 중 → 릴레이 제한 여부를 이 스크립트에서 확인하지 않으므로, 보수적으로 '취약' 처리
        content.append("")
        content.append("- ps -ef 명령어 결과를 통해 Sendmail 관련 데몬 프로세스가 구동 중인 것으로 확인됨.")
        content.append("- 이 스크립트 버전에서는 sendmail.cf 등 세부 설정을 자동 분석하지 않으므로,")
        content.append("  릴레이 제한이 설정되어 있는지 여부를 코드만으로 확정하기 어렵지만,")
        content.append("  가이드 기준에 따라 SMTP 서비스 사용 시 릴레이 제한 설정이 필수적이므로,")
        content.append("  자동 점검 단계에서는 보수적으로 '취약' 상태로 분류하고 수동 점검을 권고함.")
        content.append("")
        content.append("⇒ 권장값 : SMTP(Sendmail) 사용 시, sendmail.cf 및 access.db, 인증/방화벽 설정 등을 통해")
        content.append("           오픈 릴레이가 되지 않도록 릴레이 제한을 명확히 설정할 것")
        content.append("   현재값 : Sendmail 데몬 구동 중 (상세 릴레이 제한 설정은 수동 점검 필요)")
        content.append("")
        content.append("[최종 판단] 취약 (수동 점검 필요)")
        overall_status = "취약"

    # 엑셀 출력용 결과 추가
    add_result_from_title(title, overall_status, content)

    # 메인 보고서용 반환
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-32 : 일반사용자의 Sendmail 실행 방지
# ---------------------------------------------------------
def check_u32_sendmail_restrictqrun():
    """
    [U-32] 일반사용자의 Sendmail 실행 방지 점검

    - ps -ef | grep sendmail | grep -v "grep" 으로 SMTP(Sendmail) 사용 여부 확인
    - Sendmail 미사용: 이 항목 관점에서 '양호'
    - Sendmail 사용:
      /etc/mail/sendmail.cf 에서 PrivacyOptions 내 restrictqrun 옵션 포함 여부 확인
      · 포함 → 일반 사용자의 q 옵션 실행 방지 설정 되어 있으므로 '양호'
      · 미포함 / 설정 확인 불가 → '취약' (또는 수동 점검 필요)
    """
    title = "[U-32] 일반사용자의 Sendmail 실행 방지"
    content = []
    print("  → [U-32] 일반사용자의 Sendmail 실행 방지 점검 중...")

    # -----------------------------------------------------
    # 0. 설명 블록
    # -----------------------------------------------------
    content.append("[U-32] 일반사용자의 Sendmail 실행 방지")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : SMTP 서비스 사용 시 일반 사용자의 q 옵션(restrictqrun) 제한 여부 점검")
    content.append("점검목적 : 일반 사용자가 Sendmail의 q 옵션을 임의로 사용할 수 없도록 제한하여,")
    content.append("          메일 큐 강제 삭제(drop) 또는 설정 조회로 인한 SMTP 서비스 오류를 방지하기 위함")
    content.append("보안위협 :")
    content.append("  - 일반 사용자가 q 옵션을 이용하여 메일 큐를 강제로 삭제하거나,")
    content.append("    Sendmail 설정/메일 큐 상태를 조회할 수 있는 경우,")
    content.append("    악의적으로 SMTP 서버의 서비스 장애를 유발할 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : SMTP 서비스 미사용 또는, 일반 사용자의 Sendmail 실행 방지가 설정된 경우")
    content.append("  - 취약 : SMTP 서비스 사용 및 일반 사용자의 Sendmail 실행 방지가 설정되어 있지 않은 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append('  1) Sendmail(SMTP) 서비스 구동 여부 확인')
    content.append('     - ps -ef | grep sendmail | grep -v "grep"')
    content.append("")
    content.append("  2) (Sendmail 사용 시) sendmail.cf 내 restrictqrun 옵션 설정 여부 확인")
    content.append("     - grep -v '^ *#' /etc/mail/sendmail.cf | grep PrivacyOptions")
    content.append("       · PrivacyOptions 항목에 restrictqrun 옵션이 포함되어 있는지 점검")
    content.append("")

    # -----------------------------------------------------
    # 1) Sendmail 프로세스 구동 여부 확인
    # -----------------------------------------------------
    content.append("<판단근거>")
    content.append("1) Sendmail(SMTP) 서비스 구동 여부 확인")
    content.append("")
    content.append("   [실행 명령]")
    content.append('   ps -ef | grep sendmail | grep -v "grep"')

    sendmail_running = False
    ps_output = ""

    try:
        result = subprocess.run(
            ["ps", "-ef"],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        ps_output = result.stdout or ""
    except Exception as e:
        ps_output = f"(ps 명령 실행 중 예외 발생: {e})"

    ps_lines = ps_output.splitlines()
    show_lines = ps_lines[:20]
    if show_lines:
        content.append("")
        content.append("   [실행 결과 일부]")
        for line in show_lines:
            content.append(f"   {line}")
    else:
        content.append("")
        content.append("   [실행 결과]")
        content.append("   (ps -ef 결과가 비어 있거나 읽어오지 못했음)")
    content.append("")

    for line in ps_lines:
        if "sendmail" in line and "grep" not in line:
            sendmail_running = True
            break

    # -----------------------------------------------------
    # 2) 최종 판단 분기
    # -----------------------------------------------------
    content.append("[종합 판단]")

    if not sendmail_running:
        # SMTP(Sendmail) 미사용 → 이 항목 관점에서 양호
        content.append("")
        content.append("- ps -ef 명령어 결과를 통해 Sendmail 관련 데몬 프로세스가 조회되지 않아,")
        content.append("  현재 이 서버는 Sendmail 기반 SMTP 서비스를 사용하지 않는 것으로 판단됨.")
        content.append("- SMTP 서비스를 사용하지 않는 경우,")
        content.append("  일반 사용자의 q 옵션(restrictqrun) 사용으로 인한 메일 큐 강제 삭제/서비스 장애 위험은 존재하지 않음.")
        content.append("- 가이드 기준(양호 : SMTP 서비스 미사용 또는, 일반 사용자의 Sendmail 실행 방지 설정 /")
        content.append("               취약 : SMTP 서비스 사용 및 실행 방지 미설정)에 따라,")
        content.append('  본 서버는 SMTP(Sendmail) 서비스를 사용하지 않는 환경으로서 "양호" 판단 기준에 해당함.')
        content.append("")
        content.append("⇒ 권장값 : SMTP(Sendmail) 서비스를 사용하지 않거나, 사용할 경우 sendmail.cf의 PrivacyOptions에")
        content.append("           restrictqrun 옵션을 포함하여 일반 사용자의 q 옵션 실행을 제한할 것")
        content.append("   현재값 : Sendmail 관련 데몬 프로세스 미구동 (SMTP 서비스 미사용 상태로 판단됨)")
        content.append("")
        content.append("[최종 판단] 양호")
        overall_status = "양호"

        # 엑셀용 결과 추가
        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # -----------------------------------------------------
    # 여기까지 왔으면 Sendmail은 '구동 중'인 상태 → sendmail.cf 점검
    # -----------------------------------------------------
    content.append("")
    content.append("2) sendmail.cf 내 restrictqrun 옵션 설정 여부 확인")
    content.append("")

    sendmail_cf_path = "/etc/mail/sendmail.cf"
    lines = read_file(sendmail_cf_path)  # 네가 이미 만들어 놓은 read_file 재사용

    if not lines:
        # 파일이 없거나 읽기 실패 → 보수적으로 취약
        content.append(f"   - {sendmail_cf_path} 파일을 읽지 못했거나, 파일이 존재하지 않음.")
        content.append("")
        content.append("   [판단]")
        content.append("   - Sendmail 서비스는 구동 중이지만, sendmail.cf 설정 파일을 확인할 수 없어")
        content.append("     일반 사용자의 q 옵션(restrictqrun) 제한 여부를 판단할 수 없음.")
        content.append("   - 자동 점검 단계에서는 보수적으로 '취약' 상태로 분류하고, 설정 파일 경로 및 내용을 수동 점검할 것을 권고함.")
        content.append("")
        content.append("⇒ 권장값 : sendmail.cf의 PrivacyOptions 항목에 restrictqrun 옵션을 포함하여")
        content.append("           일반 사용자의 q 옵션 실행을 제한할 것")
        content.append("   현재값 : Sendmail 데몬 구동 중이나, sendmail.cf 내용을 확인할 수 없음 (수동 점검 필요)")
        content.append("")
        content.append("[최종 판단] 취약 (수동 점검 필요)")
        overall_status = "취약"

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # 주석 제거 + PrivacyOptions 라인 추출
    privacy_lines = []
    for raw in lines:
        line = raw.rstrip("\n")
        # 주석(#) 라인 skip
        if re.match(r'^\s*#', line):
            continue
        if "PrivacyOptions" in line:
            privacy_lines.append(line)

    restrict_found = False
    for pl in privacy_lines:
        if "restrictqrun" in pl.lower():
            restrict_found = True
            break

    if privacy_lines:
        content.append("   - /etc/mail/sendmail.cf 내 PrivacyOptions 관련 설정 라인:")
        for pl in privacy_lines:
            content.append(f"     {pl}")
    else:
        content.append("   - /etc/mail/sendmail.cf 내에서 PrivacyOptions 설정 라인을 찾지 못했음.")
    content.append("")

    # -----------------------------------------------------
    # 3) restrictqrun 포함 여부에 따른 최종 판단
    # -----------------------------------------------------
    if restrict_found:
        content.append("   [판단]")
        content.append("   - sendmail.cf 내 PrivacyOptions 설정에 'restrictqrun' 옵션이 포함되어 있어,")
        content.append("     일반 사용자의 q 옵션 실행(메일 큐 강제 삭제 등)을 제한하고 있는 것으로 판단됨.")
        content.append("")
        content.append("⇒ 권장값 : SMTP(Sendmail) 사용 시, PrivacyOptions에 restrictqrun 옵션을 포함하여")
        content.append("           일반 사용자의 q 옵션 실행을 제한할 것")
        content.append("   현재값 : Sendmail 데몬 구동 중이며, PrivacyOptions에 restrictqrun 옵션이 설정되어 있음")
        content.append("")
        content.append("[최종 판단] 양호")
        overall_status = "양호"
    else:
        content.append("   [판단]")
        content.append("   - Sendmail 서비스는 구동 중이나, sendmail.cf 내 PrivacyOptions 설정에서")
        content.append("     'restrictqrun' 옵션을 찾지 못했음.")
        content.append("   - 일반 사용자가 q 옵션을 이용하여 메일 큐를 강제 삭제하거나 설정을 조회할 수 있는 여지가 있어,")
        content.append("     SMTP 서비스 장애를 유발할 위험이 존재함.")
        content.append("")
        content.append("⇒ 권장값 : sendmail.cf의 PrivacyOptions 항목에 restrictqrun 옵션을 포함하여")
        content.append("           일반 사용자의 q 옵션 실행을 제한할 것")
        content.append("   현재값 : Sendmail 데몬 구동 중, PrivacyOptions 내 restrictqrun 옵션 미설정")
        content.append("")
        content.append("[최종 판단] 취약")
        overall_status = "취약"

    # 엑셀 결과 저장
    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)


# --------------------------------------------------------- #
#                       U-34 ~ U42                          #
# --------------------------------------------------------- #
# ---------------------------------------------------------
# U-34 : DNS Zone Transfer 설정
# ---------------------------------------------------------
def check_u34_dns_zone_transfer():
    """
    [U-34] DNS Zone Transfer 설정 점검

    - DNS(named/bind9) 서비스 사용 여부 확인
    - BIND 설정 파일들에서 zone / allow-transfer 설정 확인
    - Ubuntu 기준으로 /etc/bind 아래 파일들을 우선 확인
    """

    title = "[U-34] DNS Zone Transfer 설정"
    content = []
    print("  → [U-34] DNS Zone Transfer 설정 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : Secondary Name Server로만 Zone 정보 전송 제한 여부 점검")
    content.append("점검목적 : 허가되지 않은 사용자에게 Zone Transfer를 제한하여")
    content.append("           호스트 정보, 시스템 정보 등 중요 정보 유출을 방지하기 위함")
    content.append("보안위협 : 비인가자가 Zone Transfer를 이용해 Zone 정보를 전송받을 경우,")
    content.append("           호스트 정보, 시스템 정보, 네트워크 구성 형태 등 내부 정보가 노출될 수 있음")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : DNS 서비스를 사용하지 않거나,")
    content.append("           DNS 서비스를 사용하더라도 Zone Transfer를 허가된 Secondary NS(IP/ACL)로만 제한한 경우")
    content.append("  - 취약 : DNS 서비스를 사용하면서, 사용자 정의 zone에 대해")
    content.append("           Zone Transfer를 모든 사용자(any)에게 허용하거나,")
    content.append("           제한 설정(allow-transfer)이 전혀 없는 경우")
    content.append("")
    content.append("1) DNS(named/bind9) 서비스 사용 여부 확인")
    content.append("   - systemctl is-active bind9 / named")
    content.append("   - 두 서비스 모두 비활성(active 아님)인 경우 → DNS 미사용으로 판단(해당 없음, 양호)")
    content.append("")
    content.append("2) DNS 서비스를 사용하는 경우")
    content.append("   - /etc/bind/named.conf 등 설정 파일에서 zone 정의와 allow-transfer 설정 확인")
    content.append("   - 사용자 정의(조직 도메인) zone이 있는지 확인")
    content.append("   - allow-transfer 설정이 any 인지, 특정 IP/ACL로 제한되어 있는지,")
    content.append("     또는 설정 자체가 없는지 분석")
    content.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content.append("<판단근거>")

    overall_status = None  # '양호' 또는 '취약'

    # -----------------------------------------------
    # 1) DNS 서비스 동작 여부 확인
    # -----------------------------------------------
    content.append("1) DNS(named/bind9) 서비스 동작 여부 확인")

    dns_running = False
    active_service = None
    service_status = {}

    for svc in ("bind9", "named"):
        try:
            result = subprocess.run(
                ["systemctl", "is-active", svc],
                stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL,
                text=True,
            )
            status = result.stdout.strip() if result.stdout else ""
            service_status[svc] = status
            content.append(f"  - systemctl is-active {svc} → '{status}'")
            if status == "active":
                dns_running = True
                active_service = svc
                break
        except Exception as e:
            service_status[svc] = f"error: {e}"
            content.append(f"  - systemctl is-active {svc} 실행 중 예외 발생: {e}")

    if not dns_running:
        content.append("")
        content.append("  [판단]")
        content.append("  - bind9, named 두 서비스 모두 'active' 상태가 아니므로 DNS 서버를 운영하지 않는 것으로 판단한다.")
        content.append("")
        content.append("  - 권장값 : Zone Transfer는 허가된 Secondary Name Server IP(또는 ACL)로만 제한되어야 함")
        content.append("  - 현재값 : DNS 서비스를 사용하지 않아 Zone Transfer 자체가 발생하지 않는 상태")
        overall_status = "양호"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append(f"  - systemctl is-active {active_service} 결과가 'active'이므로 DNS 서버가 동작 중임")
    content.append("  - 따라서 해당 DNS 서버의 zone 및 Zone Transfer 설정을 추가로 점검함")
    content.append("")

    # -----------------------------------------------
    # 2) BIND 설정 파일 존재 여부
    # -----------------------------------------------
    content.append("2) BIND 설정 파일 존재 여부 확인")

    candidate_files = [
        "/etc/bind/named.conf",
        "/etc/bind/named.conf.options",
        "/etc/bind/named.conf.local",
        "/etc/bind/named.conf.default-zones",
        "/etc/named.conf",  # (다른 계열 대비: 있으면 참고만, 없으면 무시)
    ]
    existing_files = [p for p in candidate_files if os.path.exists(p)]

    content.append("  - 점검 대상 후보 경로:")
    for p in candidate_files:
        mark = "[존재]" if p in existing_files else "[없음]"
        content.append(f"      * {mark} {p}")

    if not existing_files:
        content.append("")
        content.append("  [판단]")
        content.append("  - DNS 서비스는 active 상태지만, 위 후보 경로에서 어느 설정 파일도 찾지 못했다.")
        content.append("  - zone 및 allow-transfer 설정 확인이 불가능한 상태이므로,")
        content.append("    보안 점검 관점에서 안전하다고 볼 수 없다.")
        content.append("")
        content.append("  - 권장값 : 설정 파일에서 사용자 정의 zone에 대해 allow-transfer로")
        content.append("             허가된 Secondary NS IP(또는 ACL)만 허용해야 함")
        content.append("  - 현재값 : DNS 서버는 동작 중이나, 설정 파일 부재(또는 비표준 경로)로 인해")
        content.append("             Zone Transfer 제한 여부를 확인할 수 없는 상태")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  - 다음 경로에서 BIND 설정 파일을 확인하였음:")
    for p in existing_files:
        content.append(f"      * {p}")
    content.append("")

    # -----------------------------------------------
    # 3) zone / allow-transfer 설정 분석
    # -----------------------------------------------
    content.append("3) zone 및 allow-transfer 설정 분석")

    default_zones = {".", "localhost", "127.in-addr.arpa", "0.in-addr.arpa", "255.in-addr.arpa"}
    zone_names = set()
    allow_lines = []
    allow_any = False
    allow_specific = False

    zone_pattern = re.compile(r'zone\s+"([^"]+)"')
    allow_pattern = re.compile(r'allow-transfer\s*\{([^}]*)\};')

    for path in existing_files:
        lines = read_file(path)
        if not lines:
            content.append(f"  - {path}: 내용 없음 또는 읽기 실패")
            continue

        content.append(f"  - {path}: zone / allow-transfer 구문 분석")
        for raw in lines:
            line = raw.strip()
            if not line:
                continue
            if line.startswith("#") or line.startswith("//"):
                continue

            # zone "..." 잡기
            m_zone = zone_pattern.search(line)
            if m_zone:
                zname = m_zone.group(1)
                zone_names.add(zname)
                content.append(f"      · zone 정의 발견: zone \"{zname}\" ...")

            # allow-transfer 줄
            if "allow-transfer" in line:
                allow_lines.append(f"{path}: {line}")
                content.append(f"      · allow-transfer 설정 발견: {line}")
                m_allow = allow_pattern.search(line)
                if m_allow:
                    body = m_allow.group(1)
                    body_stripped = body.strip()
                    if "any" in body_stripped:
                        allow_any = True
                        content.append("        → allow-transfer 내에 'any' 문자열 포함됨")
                    else:
                        allow_specific = True
                        content.append("        → 'any'가 아니므로 특정 IP 또는 ACL로 제한된 것으로 간주")
                else:
                    content.append("        → allow-transfer 구문 파싱 실패 (여러 줄 사용 등)")

    content.append("")
    content.append("4) 사용자 정의(조직) zone 존재 여부 판단")

    if zone_names:
        content.append("  - 발견된 전체 zone 이름:")
        for z in sorted(zone_names):
            mark = "[기본 zone]" if z in default_zones else "[사용자 정의 후보]"
            content.append(f"      * {z} {mark}")
    else:
        content.append("  - 어떤 zone 정의도 발견되지 않음")

    custom_zones = [z for z in zone_names if z not in default_zones]

    if not custom_zones:
        content.append("")
        content.append("  [판단]")
        if not zone_names:
            content.append("  - zone 정의 자체가 없거나, localhost/기본 zone 외의 zone이 없다.")
        else:
            content.append("  - 발견된 zone들은 모두 '.', 'localhost', '127.in-addr.arpa', '0.in-addr.arpa',")
            content.append("    '255.in-addr.arpa' 등 기본 zone에 해당한다.")
        content.append("  - 이러한 기본 zone들은 조직 내부 도메인(서버 호스트명/내부 IP 구조 등)을 포함하지 않는다.")
        content.append("")
        content.append("  - 권장값 : 조직 도메인 zone에 대해서만 Zone Transfer 제한을 엄격히 적용해야 함")
        content.append("  - 현재값 : 조직 도메인용 사용자 정의 zone이 존재하지 않아,")
        content.append("             Zone Transfer를 통해 유출될 조직 도메인 정보가 없는 상태")
        overall_status = "양호"
        content.append("  ⇒ U-34 항목의 직접적인 대상이 되는 조직 도메인 zone이 없어 '양호(해당 없음)'으로 판단함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append(f"  - 기본 zone을 제외한 사용자 정의(조직) zone 발견: {', '.join(custom_zones)}")
    content.append("  - 이 zone들에 대한 Zone Transfer 제한 설정(allow-transfer)을 확인해야 함")
    content.append("")

    # -----------------------------------------------
    # 5) allow-transfer 설정 유무 및 내용에 따른 판단
    # -----------------------------------------------
    content.append("5) allow-transfer 설정 유무 및 내용 확인")

    if not allow_lines:
        content.append("  - 어떤 설정 파일에서도 allow-transfer 설정을 찾지 못함")
        content.append("")
        content.append("  [판단]")
        content.append("  - 사용자 정의 zone은 존재하지만, Zone Transfer를 제한하는 allow-transfer 설정이 전혀 없다.")
        content.append("  - 기본 동작이 엄격할 수도 있으나, 명시적 제한이 없는 상태는 보안상 위험 요소로 본다.")
        content.append("")
        content.append("  - 권장값 : 사용자 정의 zone에 대해 allow-transfer로 허가된 Secondary NS IP/ACL만 명시적으로 허용해야 함")
        content.append("  - 현재값 : 사용자 정의 zone이 존재하지만 allow-transfer 설정이 없어,")
        content.append("             비인가 호스트의 Zone Transfer 요청을 차단하는 구체적인 제한이 없는 상태")
        overall_status = "취약"
        content.append("  ⇒ 비인가자가 Zone Transfer를 통해 조직의 zone 정보를 가져갈 수 있는 여지가 있어 '취약'으로 판단함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("  - 다음과 같은 allow-transfer 설정들이 발견되었음:")
    for l in allow_lines:
        content.append(f"      * {l}")
    content.append("")

    # case 1: any 포함 → 취약
    if allow_any:
        content.append("  [판단]")
        content.append("  - allow-transfer 설정 내용에 'any'가 포함된 항목이 존재함.")
        content.append("    예) allow-transfer { any; };")
        content.append("  - 이는 모든 호스트에 대해 Zone Transfer 요청을 허용하는 효과를 가져온다.")
        content.append("")
        content.append("  - 권장값 : 허가된 Secondary Name Server IP 또는 ACL로만 Zone Transfer를 제한해야 함")
        content.append("  - 현재값 : allow-transfer에 'any'가 사용되어, 모든 호스트에 Zone Transfer를 허용하는 상태")
        overall_status = "취약"
        content.append("  ⇒ 비인가자가 Zone Transfer를 악용해 조직의 zone 정보를 통째로 획득할 수 있으므로 '취약'으로 판단함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # case 2: any는 없고, 특정 IP/ACL로 제한된 것으로 간주 → 양호
    if allow_specific:
        content.append("  [판단]")
        content.append("  - allow-transfer 설정이 존재하며, 'any' 문자열은 포함되어 있지 않다.")
        content.append("  - 이 스크립트에서는 'any'가 아닌 경우를, Secondary NS 등 특정 대상(IP/ACL)으로 제한된 상태로 간주한다.")
        content.append("")
        content.append("  - 권장값 : 허가된 Secondary Name Server(IP/ACL)로만 Zone Transfer를 제한해야 함")
        content.append("  - 현재값 : 사용자 정의 zone에 대해 allow-transfer가 특정 IP/ACL로 제한된 상태로 설정되어 있음")
        overall_status = "양호"
        content.append("  ⇒ 사용자 정의 zone의 Zone Transfer가 임의 호스트가 아닌 특정 대상에게만 허용되어 있어 '양호'로 판단함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # case 3: allow-transfer는 있는데 파싱 실패 → 보수적으로 취약
    content.append("  [판단]")
    content.append("  - allow-transfer 설정이 존재하지만, 이 스크립트에서 내용을 정확히 해석하지 못했다.")
    content.append("    (여러 줄에 나뉘어 있거나 include된 파일 내부에 복잡하게 작성된 경우 등)")
    content.append("  - 실제로는 제한이 있을 수도 있지만 자동 점검만으로는 보안 수준을 확정할 수 없다.")
    content.append("")
    content.append("  - 권장값 : 허가된 Secondary Name Server(IP/ACL)로만 Zone Transfer를 제한하도록")
    content.append("             allow-transfer를 명확하게 설정해야 함")
    content.append("  - 현재값 : allow-transfer 구문은 존재하지만 내용이 불명확하여")
    content.append("             실제로 어떤 호스트에게 Zone Transfer가 허용되는지 알 수 없는 상태")
    overall_status = "취약"
    content.append("  ⇒ 구성 상태가 불명확하므로 보수적으로 '취약'으로 분류하고, 수동 점검을 권고함")
    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-35 : Apache 디렉터리 옵션(Indexes) 설정 점검 (Ubuntu 24.04 + apache2 전용)
# ---------------------------------------------------------
def check_u35_apache_directory_indexes():
    """
    [U-35] 서비스 관리 > 웹서비스 디렉토리 리스팅 제거

    - Ubuntu 24.04, apache2 대상
    - /etc/apache2/apache2.conf 의 <Directory> 블록에서
      Options Indexes 사용 여부 및 Require all granted 여부 점검
    """

    title = "[U-35] 웹서비스 디렉토리 리스팅 제거"
    content = []
    print("  → [U-35] Apache 디렉터리 옵션(Indexes) 설정 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 디렉터리 검색(Directory Listing) 기능 활성화 여부 점검")
    content.append("점검목적 : 외부에서 디렉터리 내 모든 파일에 대한 목록 열람을 제한하여,")
    content.append("           웹 서버 구조, 백업 파일, 소스 코드, 민감 파일 등의 노출을 방지하기 위함")
    content.append("보안위협 : 디렉터리 검색 기능(Indexes)이 활성화되어 있으면,")
    content.append("           인덱스 파일(index.html 등)이 없을 때 디렉터리 내 파일 목록이 화면에 표시되어")
    content.append("           웹 서버 구조 및 비공개 파일이 노출될 수 있음")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 디렉터리 검색 기능(Options Indexes)을 사용하지 않는 경우")
    content.append("  - 취약 : 디렉터리 검색 기능(Options Indexes)을 사용하는 경우")
    content.append("")
    content.append("1) apache2 서비스 동작 여부 확인")
    content.append("   - systemctl is-active apache2")
    content.append("   - 웹 서비스 미사용 시, 본 항목은 '해당 없음(양호)' 처리")
    content.append("")
    content.append("2) Apache 설정 파일 분석")
    content.append("   - /etc/apache2/apache2.conf 파일에서 <Directory> 블록을 찾는다.")
    content.append("   - 각 디렉터리에 대해 Options / Require 설정을 확인한다.")
    content.append("     · Options에 Indexes 또는 +Indexes가 포함되어 있는지")
    content.append("     · Require all granted 로 외부 접근이 허용되어 있는지")
    content.append("")
    content.append("3) 보안 판단")
    content.append("   - 외부에서 접근 가능한 디렉터리(Require all granted)에서")
    content.append("     Options Indexes가 활성화되어 있으면 취약으로 판단한다.")
    content.append("   - Indexes가 없거나 -Indexes로 비활성화된 경우 양호로 판단한다.")
    content.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content.append("<판단근거>")

    overall_status = None

    # -----------------------------------------------
    # 1) apache2 서비스 동작 여부 확인
    # -----------------------------------------------
    content.append("1) apache2 서비스 동작 여부 확인")

    try:
        result = subprocess.run(
            ["systemctl", "is-active", "apache2"],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        status = result.stdout.strip() if result.stdout else ""
        content.append(f"  - systemctl is-active apache2 → '{status}'")
    except Exception as e:
        status = f"error: {e}"
        content.append(f"  - systemctl is-active apache2 실행 중 예외 발생: {e}")

    if status != "active":
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2 서비스가 'active' 상태가 아니므로 웹 서비스를 제공하지 않는 것으로 판단한다.")
        content.append("  - 웹 서버가 동작하지 않으면 디렉터리 리스팅 취약점이 발생할 경로가 없다.")
        content.append("")
        content.append("  - 권장값 : 외부에 공개되는 디렉터리에서는 Options Indexes를 사용하지 않아야 함")
        content.append("  - 현재값 : Apache 웹 서비스 미사용 (apache2 비활성)")
        overall_status = "양호"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append("  - apache2 서비스가 active 상태이므로, 웹 디렉터리 설정(Options/Require)을 분석한다.")
    content.append("")

    # -----------------------------------------------
    # 2) apache2.conf 존재 여부 확인
    # -----------------------------------------------
    conf_path = "/etc/apache2/apache2.conf"
    content.append("2) /etc/apache2/apache2.conf 파일 확인")

    if not os.path.exists(conf_path):
        content.append(f"  - {conf_path} 파일이 존재하지 않는다.")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache 웹 서버는 동작 중이지만, 메인 설정 파일을 찾을 수 없어")
        content.append("    디렉터리별 Options/Require 설정을 확인할 수 없다.")
        content.append("")
        content.append("  - 권장값 : /etc/apache2/apache2.conf 등 표준 경로에서 <Directory>별로")
        content.append("             Options Indexes를 비활성화하거나 사용하지 않도록 명확히 설정해야 함")
        content.append("  - 현재값 : apache2는 동작 중이나 설정 파일 경로가 비표준 또는 부재 상태로,")
        content.append("             디렉터리 리스팅 활성 여부를 확인할 수 없음")
        overall_status = "취약"
        content.append("  ⇒ 구성 상태가 불명확하므로 보수적으로 '취약'으로 판단함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    lines = read_file(conf_path)
    if not lines:
        content.append(f"  - {conf_path} 파일은 있으나 내용이 비어 있거나 읽기 실패.")
        content.append("")
        content.append("  [판단]")
        content.append("  - <Directory> 블록 및 Options 설정을 확인할 수 없으므로,")
        content.append("    디렉터리 리스팅 활성 여부를 판단하기 어렵다.")
        content.append("")
        content.append("  - 권장값 : apache2.conf 내에서 디렉터리별 Options를 명확히 설정하고,")
        content.append("             Indexes를 사용하지 않도록 구성해야 함")
        content.append("  - 현재값 : 설정 내용을 읽을 수 없어 디렉터리 리스팅 설정 상태를 알 수 없음")
        overall_status = "취약"
        content.append("  ⇒ 구성 상태가 불명확하므로 보수적으로 '취약'으로 판단함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append(f"  - 분석 대상 설정 파일: {conf_path}")
    content.append("")

    # -----------------------------------------------
    # 3) <Directory> 블록 파싱
    # -----------------------------------------------
    content.append("3) <Directory> 블록 분석 (Options / Require 설정 확인)")

    directory_infos = []

    dir_start_pattern = re.compile(r'<Directory\s+"?([^">]+)"?\s*>', re.IGNORECASE)
    dir_end_pattern = re.compile(r'</Directory\s*>', re.IGNORECASE)

    in_dir = False
    current_dir = None
    info = None

    for raw in lines:
        line = raw.strip()

        # <Directory> 시작
        if not in_dir:
            m_start = dir_start_pattern.search(line)
            if m_start:
                current_dir = m_start.group(1)
                in_dir = True
                info = {
                    "path": current_dir,
                    "file": conf_path,
                    "options_tokens": [],
                    "options_lines": [],
                    "require_lines": [],
                }
            continue
        else:
            # 디렉터리 블록 종료
            if dir_end_pattern.search(line):
                directory_infos.append(info)
                in_dir = False
                current_dir = None
                info = None
                continue

            # 블록 내 주석/빈 줄 스킵
            if not line or line.startswith("#"):
                continue

            lower = line.lower()
            # Options 줄
            if lower.startswith("options"):
                info["options_lines"].append(line)
                parts = line.split(None, 1)
                if len(parts) == 2:
                    opts_part = parts[1]
                    tokens = opts_part.split()
                    info["options_tokens"].extend(tokens)
            # Require 줄
            elif lower.startswith("require"):
                info["require_lines"].append(line)

    if not directory_infos:
        content.append("  - 어떤 <Directory> 블록도 발견되지 않음")
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2.conf 내에 <Directory> 블록이 없어, 디렉터리별 접근 정책이 명시적으로 선언되어 있지 않다.")
        content.append("  - 다른 include 파일에서 설정되었을 수도 있으나, 본 스크립트 기준으로는 확인 불가.")
        content.append("")
        content.append("  - 권장값 : 웹 문서 루트(/var/www/, /var/www/html 등)에 대해")
        content.append("             <Directory> 블록을 사용하여 Require / Options를 명확히 설정하고,")
        content.append("             Indexes를 사용하지 않도록 구성해야 함")
        content.append("  - 현재값 : apache2.conf에서 디렉터리별 설정을 확인할 수 없어,")
        content.append("             디렉터리 리스팅 활성 여부를 판단할 수 없는 상태")
        overall_status = "취약"
        content.append("  ⇒ 구성이 불명확하므로 보수적으로 '취약'으로 판단하고, 추가 수동 점검을 권고함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # 디렉터리 블록 요약 출력
    content.append("  - 발견된 <Directory> 블록 요약:")
    for d in directory_infos:
        content.append(f"      * 디렉터리: {d['path']} (파일: {d['file']})")
        if d["options_lines"]:
            for ol in d["options_lines"]:
                content.append(f"          - Options: {ol}")
        else:
            content.append("          - Options: (명시적 설정 없음)")
        if d["require_lines"]:
            for rl in d["require_lines"]:
                content.append(f"          - Require: {rl}")
        else:
            content.append("          - Require: (명시적 설정 없음)")
    content.append("")

    # -----------------------------------------------
    # 4) Indexes 활성화 여부 분석
    # -----------------------------------------------
    content.append("4) 외부 접근 가능한 디렉터리에서 Indexes 옵션 활성 여부 분석")

    public_dirs = []
    vulnerable_dirs = []

    for d in directory_infos:
        path = d["path"]
        opts = d["options_tokens"]
        require_lines = d["require_lines"]

        require_all_granted = False
        require_all_denied = False
        for rl in require_lines:
            l = rl.lower()
            if "require all granted" in l:
                require_all_granted = True
            elif "require all denied" in l:
                require_all_denied = True

        has_indexes = any(tok == "Indexes" or tok == "+Indexes" for tok in opts)
        has_noindexes = any(tok == "-Indexes" for tok in opts)

        is_public = require_all_granted

        if is_public:
            public_dirs.append((d, has_indexes, has_noindexes, require_all_denied))

        # 취약 조건: 외부 접근 가능 + Indexes 활성 + -Indexes 없음
        if is_public and has_indexes and not has_noindexes:
            vulnerable_dirs.append(d)

    if public_dirs:
        content.append("  - Require all granted (외부 접근 허용) 디렉터리들:")
        for d, has_indexes, has_noindexes, _ in public_dirs:
            idx_str = "예" if has_indexes else "아니오"
            noidx_str = "예" if has_noindexes else "아니오"
            content.append(f"      * {d['path']} (파일: {d['file']})")
            content.append(f"          - Options 토큰: {d['options_tokens'] or '(없음)'}")
            content.append(f"          - Indexes 포함 여부: {idx_str}")
            content.append(f"          - -Indexes 포함 여부: {noidx_str}")
    else:
        content.append("  - Require all granted 로 설정된 디렉터리가 없음")
    content.append("")

    # -----------------------------------------------
    # 5) 최종 판단 (권장값/현재값 정리)
    # -----------------------------------------------
    content.append("5) 최종 판단")

    # 취약 디렉터리가 존재하는 경우
    if vulnerable_dirs:
        content.append("  [판단]")
        content.append("  - 다음 디렉터리(들)는 외부 접근이 허용되어 있으며(Require all granted),")
        content.append("    Options에 Indexes가 포함되어 있어 디렉터리 내 파일 목록이 그대로 노출될 수 있다.")
        for d in vulnerable_dirs:
            content.append(f"      * 취약 디렉터리: {d['path']} (파일: {d['file']})")
            for ol in d["options_lines"]:
                content.append(f"          - 해당 Options 설정: {ol}")
            for rl in d["require_lines"]:
                content.append(f"          - 해당 Require 설정: {rl}")
        content.append("")
        content.append("  - 권장값 : 외부에서 접근 가능한 디렉터리(Require all granted)에서는")
        content.append("             Options에 Indexes를 포함시키지 않거나, -Indexes로 비활성화해야 함")
        content.append("  - 현재값 : 위에 나열된 디렉터리에서 Options Indexes가 활성화되어 있어,")
        content.append("             디렉터리 검색(Directory Listing)이 가능한 상태")
        overall_status = "취약"
        content.append("  ⇒ 디렉터리 구조 및 민감 파일이 노출될 위험이 있으므로 '취약'으로 판단함")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # 취약 디렉터리가 없을 때
    content.append("  [판단]")
    if not public_dirs:
        content.append("  - Require all granted 로 설정된 디렉터리가 없거나,")
        content.append("    외부에 공개되는 디렉터리에 대해서는 별도의 디렉터리 리스팅 설정이 없다.")
    else:
        content.append("  - 외부 접근이 허용된 디렉터리들(Require all granted)에 대해,")
        content.append("    Options에 Indexes가 포함되어 있지 않거나 -Indexes로 비활성화된 상태이다.")
    content.append("")
    content.append("  - 권장값 : 외부에서 접근 가능한 디렉터리에서는")
    content.append("             Options Indexes를 사용하지 않거나, -Indexes로 비활성화해야 함")
    if not public_dirs:
        content.append("  - 현재값 : apache2.conf 기준으로 외부에 공개된 디렉터리(Require all granted)가 없으므로,")
        content.append("             디렉터리 리스팅이 발생할 경로가 확인되지 않음")
    else:
        content.append("  - 현재값 : 외부 접근이 허용된 디렉터리들에서 Options Indexes가 사용되지 않았거나,")
        content.append("             -Indexes 설정을 통해 디렉터리 리스팅이 비활성화된 상태")
    overall_status = "양호"
    content.append("  ⇒ 외부 공개 디렉터리에서 디렉터리 리스팅이 허용되지 않아 '양호'로 판단함")
    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-36 : Apache 데몬 권한 제한 (Ubuntu 24.04 + apache2 전용)
# ---------------------------------------------------------
def check_u36_apache_run_user_group():
    """
    [U-36] 서비스 관리 > 웹서비스 데몬 권한 제한 (Apache 데몬 권한)

    - Ubuntu 24.04 + apache2 대상
    - 서비스: apache2
    - 설정 파일: /etc/apache2/apache2.conf
    - 환경 변수: /etc/apache2/envvars (APACHE_RUN_USER, APACHE_RUN_GROUP)

    판단 기준:
      - 양호 : Apache 데몬(User, Group)이 root 권한으로 구동되지 않는 경우
      - 취약 : Apache 데몬(User, Group)이 root 권한으로 구동되는 경우
    """

    title = "[U-36] 웹서비스 데몬 권한 제한 (Apache)"
    content = []
    print("  → [U-36] 웹서비스 데몬 권한 제한 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : Apache 데몬이 root 권한으로 구동되는지 여부 점검")
    content.append("점검목적 : Apache 데몬을 root 권한이 아닌 별도의 계정으로 구동하여,")
    content.append("           침해사고 발생 시 피해 범위 확산을 방지하기 위함")
    content.append("보안위협 : 웹서비스 데몬을 root 권한으로 실행하면, 웹서비스에서 생성/수정하는 과정에서")
    content.append("           웹서비스와 무관한 파일도 root 권한으로 쓰기가 가능하고,")
    content.append("           해킹 발생 시 root 권한이 그대로 노출될 수 있음")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : Apache 데몬(User, Group)이 root 권한으로 구동되지 않는 경우")
    content.append("  - 취약 : Apache 데몬(User, Group)이 root 권한으로 구동되는 경우")
    content.append("")
    content.append("1) Apache2 서비스 사용 여부 확인")
    content.append("   - systemctl is-active apache2")
    content.append("   - 웹 서버가 동작하지 않으면, 본 항목은 '해당 없음(양호)' 처리")
    content.append("")
    content.append("2) Apache2를 사용하는 경우")
    content.append("   - /etc/apache2/apache2.conf 파일에서 User, Group 지시어를 확인한다.")
    content.append("       예시:")
    content.append("         # These need to be set in /etc/apache2/envvars")
    content.append("         User ${APACHE_RUN_USER}")
    content.append("         Group ${APACHE_RUN_GROUP}")
    content.append("")
    content.append("   - User/Group에 환경변수(${APACHE_RUN_USER}, ${APACHE_RUN_GROUP})가 사용된 경우,")
    content.append("     /etc/apache2/envvars 파일에서 해당 변수의 실제 값을 확인한다.")
    content.append("       예시:")
    content.append("         export APACHE_RUN_USER=www-data")
    content.append("         export APACHE_RUN_GROUP=www-data")
    content.append("")
    content.append("   - User/Group 값이 root면 취약, root가 아닌 별도 계정이면 양호로 판단한다.")
    content.append("")

    # =====================================================
    # 3. 판단근거 (실제 점검 결과)
    # =====================================================
    content.append("<판단근거>")

    overall_status = None  # '양호' or '취약'

    # -----------------------------------------------
    # 1) apache2 서비스 동작 여부
    # -----------------------------------------------
    content.append("1) apache2 서비스 동작 여부 확인")

    try:
        result = subprocess.run(
            ["systemctl", "is-active", "apache2"],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        status = result.stdout.strip() if result.stdout else ""
        content.append(f"  - systemctl is-active apache2 → '{status}'")
    except Exception as e:
        status = f"error: {e}"
        content.append(f"  - systemctl is-active apache2 실행 중 예외 발생: {e}")

    if status != "active":
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2 서비스가 'active' 상태가 아니므로 Apache 웹 서비스를 사용하지 않는 것으로 판단한다.")
        content.append("  - 웹 서비스가 동작하지 않으면 웹 데몬 권한을 악용한 공격 경로는 존재하지 않는다.")
        content.append("  ⇒ 본 항목은 '해당 없음(양호)'으로 처리한다.")
        overall_status = "양호"
        content.append("")
        content.append("  - 권장값 : Apache 데몬은 root가 아닌 별도 계정으로 실행되어야 함")
        content.append("  - 현재값 : 웹서비스 미사용 (apache2 비활성)")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append("  - apache2 서비스가 active 상태이므로, 실제 Apache 데몬 실행 계정을 점검한다.")
    content.append("")

    # -----------------------------------------------
    # 2) apache2.conf 존재 여부
    # -----------------------------------------------
    conf_path = "/etc/apache2/apache2.conf"
    content.append("2) /etc/apache2/apache2.conf 파일 확인")

    if not os.path.exists(conf_path):
        content.append(f"  - {conf_path} 파일이 존재하지 않는다.")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache2 서비스는 동작 중이지만 기본 설정 파일을 찾을 수 없어,")
        content.append("    User/Group 설정(데몬 구동 권한)을 확인할 수 없다.")
        content.append("  - 권장값 : User/Group는 root가 아닌 별도 계정으로 명확히 설정되어야 함")
        content.append("  - 현재값 : 설정 파일 부재로 인해 실제 실행 계정을 알 수 없음")
        content.append("  ⇒ 보안 점검 관점에서 보수적으로 '취약'으로 분류한다.")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    lines = read_file(conf_path)
    if not lines:
        content.append(f"  - {conf_path} 파일을 읽었으나 내용이 비어 있거나 읽기 실패.")
        content.append("")
        content.append("  [판단]")
        content.append("  - User/Group 설정을 확인할 수 없어, Apache 데몬 실행 계정을 판단할 수 없다.")
        content.append("  - 권장값 : User/Group는 root가 아닌 별도 계정으로 설정되어야 함")
        content.append("  - 현재값 : (파일 내용 확인 불가로 인해) 알 수 없음")
        overall_status = "취약"
        content.append("  ⇒ 구성 불명확 상태로 보수적으로 '취약'으로 분류한다.")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append(f"  - 분석 대상 설정 파일: {conf_path}")
    content.append("")

    # -----------------------------------------------
    # 3) envvars에서 APACHE_RUN_USER, APACHE_RUN_GROUP 읽기
    # -----------------------------------------------
    env_path = "/etc/apache2/envvars"
    env_values = {}
    envvars_read = False

    content.append("3) /etc/apache2/envvars 파일에서 Apache 실행 계정 환경변수 확인")

    if os.path.exists(env_path):
        env_lines = read_file(env_path)
        if env_lines:
            envvars_read = True
            content.append(f"  - {env_path} 파일을 분석함")
            for raw in env_lines:
                line = raw.strip()
                if not line or line.startswith("#"):
                    continue
                m = re.match(r'export\s+([A-Za-z_][A-Za-z0-9_]*)\s*=\s*(.+)', line)
                if m:
                    var = m.group(1)
                    val = m.group(2).strip()
                    env_values[var] = val
                    content.append(f"      · {var} = {val}")
        else:
            content.append(f"  - {env_path} 파일을 읽었으나 내용이 없음")
    else:
        content.append(f"  - {env_path} 파일이 존재하지 않음")

    if not envvars_read:
        content.append("  - envvars 파일에서 Apache 실행 계정 정보를 얻지 못했음 (없거나 비어 있음).")

    content.append("")

    # -----------------------------------------------
    # 4) apache2.conf에서 User / Group 지시어 파싱
    # -----------------------------------------------
    content.append("4) apache2.conf 내 User / Group 지시어 분석")

    user_directives = []   # (원본 라인, raw_value)
    group_directives = []  # (원본 라인, raw_value)

    for raw in lines:
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        lower = line.lower()
        if lower.startswith("user "):
            parts = line.split(None, 1)
            raw_val = parts[1].strip() if len(parts) > 1 else ""
            user_directives.append((line, raw_val))
        elif lower.startswith("group "):
            parts = line.split(None, 1)
            raw_val = parts[1].strip() if len(parts) > 1 else ""
            group_directives.append((line, raw_val))

    if user_directives:
        content.append("  - User 지시어:")
        for line, raw_val in user_directives:
            content.append(f"      · {line}")
    else:
        content.append("  - User 지시어를 찾지 못함")

    if group_directives:
        content.append("  - Group 지시어:")
        for line, raw_val in group_directives:
            content.append(f"      · {line}")
    else:
        content.append("  - Group 지시어를 찾지 못함")

    content.append("")

    # -----------------------------------------------
    # 5) User / Group 실제 값 해석 (환경변수 치환)
    # -----------------------------------------------
    def resolve_value(raw_val):
        """
        User ${APACHE_RUN_USER}, $APACHE_RUN_USER, APACHE_RUN_USER 등일 수 있음.
        envvars에 값이 있으면 그 값으로, 없으면 None 반환.
        """
        val = raw_val.strip().strip('"').strip("'")
        # ${VAR} 또는 $VAR 형태
        m = re.match(r'\$\{?([A-Za-z_][A-Za-z0-9_]*)\}?', val)
        if m:
            varname = m.group(1)
            if varname in env_values:
                return env_values[varname]
            else:
                return None  # 변수는 쓰였지만 envvars에서 정의 안 됨 → 알 수 없음
        return val  # 그냥 문자열(직접 계정명)인 경우

    content.append("5) User / Group 실제 실행 계정 해석")
    run_user = None
    run_group = None
    env_unresolved = False  # envvars에 없는 변수 사용 여부

    if user_directives:
        line, raw_val = user_directives[0]  # 첫 번째 User 기준
        resolved = resolve_value(raw_val)
        if resolved is None and ('$' in raw_val or '${' in raw_val):
            env_unresolved = True
            content.append(f"  - User 지시어: {line}")
            content.append("    → 환경변수로 정의되어 있으나 envvars에서 실제 값을 찾지 못함")
        else:
            run_user = resolved
            content.append(f"  - User 지시어: {line}")
            content.append(f"    → 해석된 User 값: '{run_user}'")
    else:
        content.append("  - User 지시어가 없어 실행 계정을 명확히 알 수 없음")

    if group_directives:
        line, raw_val = group_directives[0]  # 첫 번째 Group 기준
        resolved = resolve_value(raw_val)
        if resolved is None and ('$' in raw_val or '${' in raw_val):
            env_unresolved = True
            content.append(f"  - Group 지시어: {line}")
            content.append("    → 환경변수로 정의되어 있으나 envvars에서 실제 값을 찾지 못함")
        else:
            run_group = resolved
            content.append(f"  - Group 지시어: {line}")
            content.append(f"    → 해석된 Group 값: '{run_group}'")
    else:
        content.append("  - Group 지시어가 없어 실행 그룹을 명확히 알 수 없음")

    content.append("")

    # -----------------------------------------------
    # 6) 최종 판단 (root 여부 + 권장값/현재값 정리)
    # -----------------------------------------------
    content.append("6) 최종 판단")

    # 권장값 정리
    content.append("  - 권장값 :")
    content.append("      · Apache 데몬(User, Group)은 root가 아닌 별도 계정으로 구동되어야 함")
    content.append("        (예: www-data/www-data, apache/apache 등 비-privileged 계정)")
    content.append("")

    # 현재값 문자열 정리
    user_str = run_user if run_user is not None else "알 수 없음"
    group_str = run_group if run_group is not None else "알 수 없음"
    content.append(f"  - 현재 User 값 : {user_str}")
    content.append(f"  - 현재 Group 값 : {group_str}")
    content.append("")

    # 판단 로직
    if env_unresolved or (run_user is None and run_group is None):
        # 환경변수 정의를 못 찾았거나 User/Group 둘 다 모를 때 → 보수적으로 취약
        content.append("  [판단]")
        if env_unresolved:
            content.append("  - User/Group가 환경변수로 설정되어 있으나 envvars에서 실제 값을 찾지 못했다.")
        else:
            content.append("  - User/Group 지시어가 없거나, 실제 실행 계정을 알 수 없다.")
        content.append("  - 현재 실행 계정을 명확히 확인할 수 없어, 보안상 안전하다고 볼 수 없다.")
        overall_status = "취약"
        content.append("  ⇒ 구성 불명확 상태이므로 보수적으로 '취약'으로 판단한다.")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    is_user_root = (run_user == "root")
    is_group_root = (run_group == "root")

    if is_user_root or is_group_root:
        content.append("  [판단]")
        if is_user_root:
            content.append("  - User 값이 'root'로 설정되어 있다.")
        if is_group_root:
            content.append("  - Group 값이 'root'로 설정되어 있다.")
        content.append("  - 권장값은 root가 아닌 별도 계정이지만, 현재 root로 설정되어 있어")
        content.append("    웹서비스 취약점이 발생할 경우 시스템 전체(root 권한)로 확장될 위험이 크다.")
        overall_status = "취약"
        content.append("  ⇒ 따라서 Apache 데몬이 root 권한으로 구동되는 것으로 판단하여 '취약'으로 분류한다.")
    else:
        content.append("  [판단]")
        content.append("  - User/Group 모두 root가 아닌 별도 계정으로 설정되어 있다.")
        content.append("  - 권장값(비-privileged 계정)과 일치하므로, 웹 데몬 권한이 적절히 제한된 상태이다.")
        overall_status = "양호"
        content.append("  ⇒ Apache 데몬이 root가 아닌 별도 계정으로 구동되고 있어 '양호'로 판단한다.")

    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-37 : 웹서비스 상위 디렉토리 접근 금지
# ---------------------------------------------------------
def check_u37_prevent_parent_directory_access():
    """
    [U-37] 웹서비스 상위 디렉토리 접근 금지 점검

    - Apache(apache2) 서비스 동작 여부 확인
    - /etc/apache2/apache2.conf 의 <Directory> 블록에서 AllowOverride 값 확인
      · AllowOverride None      -> 취약
      · AllowOverride AuthConfig, All, 또는 None이 아닌 값 -> 양호
    """

    title = "[U-37] 웹서비스 상위 디렉토리 접근 금지"
    content = []
    print("  → [U-37] 웹서비스 상위 디렉토리 접근 금지 점검 중...")

    overall_status = None

    # -------------------------------------------------
    # 1) Apache 서비스 동작 여부
    # -------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : '..' 문자 사용 등으로 상위 경로로 이동이 가능한지 여부 점검")
    content.append("점검목적 : 상위 경로 이동으로 인한 중요 파일/디렉터리 접근을 제한하기 위함")
    content.append("보안위협 : 상위 경로로 이동이 가능할 경우, 하위 경로로 접속한 뒤 상위 경로로")
    content.append("           이동하여 비인가 디렉터리와 파일에 접근하는 공격이 가능해짐")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 디렉터리별 AllowOverride를 None이 아닌 값(AuthConfig, All 등)으로 설정한 경우")
    content.append("  - 취약 : AllowOverride None으로 설정하여 상위 디렉터리 접근 제어를 하지 않은 경우")
    content.append("")
    content.append("<판단근거>")
    content.append("1) Apache 웹 서버(apache2) 서비스 동작 여부 확인")

    try:
        result = subprocess.run(
            ["systemctl", "is-active", "apache2"],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        status = (result.stdout or "").strip()
        content.append(f"  - systemctl is-active apache2 → '{status}'")
    except Exception as e:
        status = f"error: {e}"
        content.append(f"  - systemctl is-active apache2 실행 중 예외 발생: {e}")

    if status != "active":
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2 서비스가 'active'가 아니므로, Apache 웹서비스를 사용하지 않는 것으로 판단함.")
        content.append("  - 웹서비스 미사용 시 상위 디렉터리 접근 취약점은 발생하지 않으므로 본 항목은 '해당 없음(양호)'.")
        content.append("")
        content.append("⇒ 권장값 : 웹서비스를 사용하는 경우 디렉터리별 AllowOverride를 적절히 설정하여")
        content.append("           상위 디렉터리 접근/인증 제어를 적용해야 함.")
        content.append("   현재값 : Apache 웹서비스 미사용 (apache2 비활성)")
        content.append("")
        content.append("[최종 판단] 양호")
        overall_status = "양호"

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append("  - apache2 서비스가 active 상태이므로, 설정 파일에서 AllowOverride 지시자를 점검함.")
    content.append("")

    # -------------------------------------------------
    # 2) apache2.conf 존재/읽기 여부
    # -------------------------------------------------
    conf_path = "/etc/apache2/apache2.conf"
    content.append("2) /etc/apache2/apache2.conf 파일 내 AllowOverride 설정 확인")

    if not os.path.exists(conf_path):
        content.append(f"  - {conf_path} 파일이 존재하지 않음.")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache2는 동작 중이지만 메인 설정 파일을 찾을 수 없어,")
        content.append("    디렉터리별 AllowOverride 설정을 확인할 수 없음.")
        content.append("")
        content.append("⇒ 권장값 : /etc/apache2/apache2.conf 및 포함된 설정 파일에서")
        content.append("           디렉터리별 AllowOverride를 None이 아닌 값으로 설정하여")
        content.append("           상위 디렉터리 접근 및 인증/접근제어 구성이 가능하도록 해야 함.")
        content.append("   현재값 : 설정 파일 부재(또는 비표준 경로)로 인해 구체 설정 확인 불가.")
        content.append("")
        content.append("[최종 판단] 취약")
        overall_status = "취약"

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    lines = read_file(conf_path)
    if not lines:
        content.append(f"  - {conf_path} 파일은 있으나 내용이 비어 있거나 읽기 실패.")
        content.append("")
        content.append("  [판단]")
        content.append("  - AllowOverride 설정을 확인할 수 없어, 상위 디렉터리 접근 제어 여부를 판단하기 어려움.")
        content.append("")
        content.append("⇒ 권장값 : apache2.conf 내 <Directory>별 AllowOverride를 명확히 설정해야 함.")
        content.append("   현재값 : 설정 내용을 읽을 수 없어 상태 확인 불가.")
        content.append("")
        content.append("[최종 판단] 취약")
        overall_status = "취약"

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # -------------------------------------------------
    # 3) <Directory> 블록에서 AllowOverride 파싱
    # -------------------------------------------------
    dir_start_pattern = re.compile(r'<Directory\s+"?([^">]+)"?\s*>', re.IGNORECASE)
    dir_end_pattern   = re.compile(r'</Directory\s*>', re.IGNORECASE)
    allow_pattern     = re.compile(r'allowoverride\s+(.+)$', re.IGNORECASE)

    in_dir = False
    current_dir = None
    current_allows = []
    dir_infos = []  # {path, allow_lines, final_value}

    for raw in lines:
        line = raw.strip()

        if not in_dir:
            m = dir_start_pattern.search(line)
            if m:
                in_dir = True
                current_dir = m.group(1)
                current_allows = []
            continue
        else:
            if dir_end_pattern.search(line):
                # 디렉터리 블록 하나 종료
                dir_infos.append({
                    "path": current_dir,
                    "allow_lines": current_allows[:],
                })
                in_dir = False
                current_dir = None
                current_allows = []
                continue

            if not line or line.startswith("#"):
                continue

            m_allow = allow_pattern.search(line)
            if m_allow:
                val = m_allow.group(1).strip()
                current_allows.append((line, val))

    if not dir_infos:
        content.append("  - apache2.conf 내에 <Directory> 블록이 없어 AllowOverride 설정을 확인할 수 없음.")
        content.append("")
        content.append("  [판단]")
        content.append("  - 별도의 디렉터리별 AllowOverride 설정이 없어, .htaccess 기반 접근/인증 제어 구성을 하기 어렵다고 볼 수 있음.")
        content.append("")
        content.append("⇒ 권장값 : 웹 문서 루트(/var/www/html 등)에 대해 <Directory> 블록과 AllowOverride를 명확히 설정해야 함.")
        content.append("   현재값 : <Directory> 블록이 없어 AllowOverride 설정이 확인되지 않음.")
        content.append("")
        content.append("[최종 판단] 취약")
        overall_status = "취약"

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("  - 발견된 <Directory> 블록 및 AllowOverride 설정:")
    for info in dir_infos:
        content.append(f"      * {info['path']}")
        if info["allow_lines"]:
            for l, v in info["allow_lines"]:
                content.append(f"          - {l}")
        else:
            content.append("          - AllowOverride 설정 없음")
    content.append("")

    # -------------------------------------------------
    # 4) AllowOverride 값 기준으로 취약/양호 판별
    # -------------------------------------------------
    vulnerable_dirs = []
    safe_dirs = []
    unknown_dirs = []

    for info in dir_infos:
        path = info["path"]
        if not info["allow_lines"]:
            unknown_dirs.append(path)
            continue

        # 마지막 AllowOverride 값을 우선 적용된 값으로 봄
        last_line, last_val = info["allow_lines"][-1]
        val_tokens = last_val.lower().split()

        if "none" in val_tokens:
            vulnerable_dirs.append((path, last_line))
        else:
            # None이 아니면 AuthConfig, All, FileInfo 등으로 제한이 걸린 것으로 보고 양호 처리
            safe_dirs.append((path, last_line))

    content.append("3) 최종 판단")
    content.append("")

    if vulnerable_dirs:
        content.append("  [판단]")
        content.append("  - 다음 디렉터리들은 AllowOverride가 'None'으로 설정되어 있어,")
        content.append("    .htaccess 기반 접근 제어/인증 구성을 적용할 수 없는 상태임:")
        for path, line in vulnerable_dirs:
            content.append(f"      · 디렉터리: {path}")
            content.append(f"        설정줄 : {line}")
        content.append("")
        if safe_dirs:
            content.append("  - 일부 디렉터리는 AllowOverride가 None이 아닌 값으로 설정되어 있으나,")
            content.append("    위에 나열된 디렉터리들은 여전히 상위 디렉터리 접근 제어 측면에서 취약할 수 있음.")
        content.append("")
        content.append("⇒ 권장값 : 웹 문서 루트 및 외부 공개 디렉터리에 대해서는 AllowOverride를")
        content.append("           AuthConfig 또는 All로 설정하여 .htaccess 기반 인증/접근제어 구성을 적용할 수 있도록 해야 함.")
        content.append("   현재값 : 위 나열된 디렉터리에서 AllowOverride None으로 설정되어 있어,")
        content.append("           상위 디렉터리 접근 제어를 위한 .htaccess 사용이 제한된 상태.")
        content.append("")
        content.append("[최종 판단] 취약")
        overall_status = "취약"
    else:
        content.append("  [판단]")
        if safe_dirs:
            content.append("  - 모든 <Directory> 블록에서 AllowOverride 값이 None이 아닌 값으로 설정되어 있음.")
            content.append("    (예: AuthConfig, All, FileInfo 등)")
            content.append("  - 이는 디렉터리별 .htaccess 파일을 사용하여 인증/접근 제어를 구성할 수 있는 상태로,")
            content.append("    상위 디렉터리 접근을 적절히 통제할 수 있다고 판단함.")
        else:
            content.append("  - AllowOverride 설정이 존재하지만 None으로 설정된 디렉터리는 없으며,")
            content.append("    별도의 취약 지점은 발견되지 않음.")
        if unknown_dirs:
            content.append("")
            content.append("  - 다만 다음 디렉터리들은 AllowOverride 설정이 명시되어 있지 않아,")
            content.append("    실제 적용되는 정책은 Apache 기본값에 의존함(추가 수동 점검 권고):")
            for path in unknown_dirs:
                content.append(f"      · {path}")
        content.append("")
        content.append("⇒ 권장값 : 외부 공개 디렉터리에 대해 AllowOverride AuthConfig 또는 All을 명시적으로 설정할 것.")
        content.append("   현재값 : AllowOverride None으로 설정된 디렉터리가 없어, 상위 디렉터리 접근 제어 구성에 문제가 없는 상태로 판단됨.")
        content.append("")
        content.append("[최종 판단] 양호")
        overall_status = "양호"

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)



# ---------------------------------------------------------
# U-38 : 웹서비스 불필요한 파일 제거
# ---------------------------------------------------------
def check_u38_apache_unnecessary_files():
    """
    [U-38] 웹서비스 불필요한 파일 제거 점검

    - Apache 설치 시 기본으로 생성되는 불필요한 manual 디렉터리 존재 여부 점검
    - Ubuntu 24.04 / apache2 기준:
      * /etc/apache2/sites-enabled/*.conf 에서 DocumentRoot 를 파싱
      * 각 DocumentRoot 아래의 manual 디렉터리 존재 여부를 확인
      * DocumentRoot 가 '/.../htdocs' 형태인 경우, 그 상위 디렉터리 아래의 /manual 도 함께 점검
    - 판단:
      * manual 디렉터리가 하나라도 존재 → '취약'
      * manual 디렉터리가 전혀 없음 → '양호'
      * 설정/DocumentRoot 를 전혀 파싱하지 못한 특이 케이스 → '참고(수동 점검 필요)'
    """
    title = "[U-38] 웹서비스 불필요한 파일 제거"
    content = []
    overall_status = None
    print("  → [U-38] 웹서비스 불필요한 파일 제거 점검 중...")

    # -----------------------------------------------------
    # 0. 제목/설명 블록
    # -----------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : Apache 설치 시 기본으로 생성되는 불필요한 파일의 삭제 여부 점검")
    content.append("점검목적 : Apache 설치 시 디폴트로 설치되는 불필요한 파일(manual 등)을 제거함을 목적으로 함")
    content.append("보안위협 : Apache 설치 시 htdocs(문서 루트) 디렉터리 내에 매뉴얼 파일이 남아 있을 경우,")
    content.append("           시스템 관련 정보가 노출되거나 해킹에 악용될 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 기본으로 생성되는 불필요한 manual 디렉터리 및 파일이 제거되어 있는 경우")
    content.append("  - 취약 : 기본으로 생성되는 불필요한 manual 디렉터리 및 파일이 제거되지 않은 경우")
    content.append("")
    content.append("점검 절차(스크립트 기준) :")
    content.append("  1) apache2 서비스 동작 여부 확인")
    content.append("  2) /etc/apache2/sites-enabled/*.conf 에서 DocumentRoot 지시자 파싱")
    content.append("  3) 각 DocumentRoot 아래의 'manual' 디렉터리 존재 여부 확인")
    content.append("     - 예: DocumentRoot /var/www/html  → /var/www/html/manual 확인")
    content.append("     - DocumentRoot 가 /usr/local/apache2/htdocs 인 경우,")
    content.append("       /usr/local/apache2/htdocs/manual 및 /usr/local/apache2/manual 경로 함께 확인")
    content.append("")
    content.append("<판단근거>")

    # -----------------------------------------------------
    # 1. Apache 서비스 동작 여부 확인
    # -----------------------------------------------------
    content.append("1) Apache 웹 서버(apache2) 서비스 동작 여부 확인")

    web_running = False
    svc = "apache2"
    svc_status = None

    try:
        result = subprocess.run(
            ["systemctl", "is-active", svc],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        svc_status = (result.stdout or "").strip()
        content.append(f"  - systemctl is-active {svc} → '{svc_status}'")
        if svc_status == "active":
            web_running = True
    except Exception as e:
        svc_status = f"error: {e}"
        content.append(f"  - systemctl is-active {svc} 실행 중 예외 발생: {e}")

    if not web_running:
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2 서비스가 'active' 상태가 아니므로, 이 서버는 Apache 웹 서비스를 사용하지 않는 것으로 간주함")
        content.append("  - 웹서비스가 동작하지 않으므로, 웹을 통해 manual 디렉터리가 노출될 가능성은 없음")
        content.append("")
        content.append("  - 권장값 : 웹 서비스를 사용하지 않거나, 사용하더라도 불필요한 manual 디렉터리가 제거된 상태")
        content.append("  - 현재값 : apache2 서비스 미사용 (웹서비스 미구동)")
        content.append("  ⇒ U-38 항목은 '양호(해당 없음)'으로 판단함")
        overall_status = "양호(해당 없음)"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append("  - systemctl is-active apache2 결과가 'active'이므로, 이 서버는 Apache 웹 서비스를 제공 중임")
    content.append("  - 따라서 실제 문서 루트(DocumentRoot)를 기준으로 manual 디렉터리 존재 여부를 점검함")
    content.append("")

    # -----------------------------------------------------
    # 2. DocumentRoot 파싱 (/etc/apache2/sites-enabled/*.conf)
    # -----------------------------------------------------
    content.append("2) Apache 가 사용하는 DocumentRoot(문서 루트) 경로 파악")

    sites_enabled_dir = "/etc/apache2/sites-enabled"
    docroots = set()

    if os.path.isdir(sites_enabled_dir):
        for fname in os.listdir(sites_enabled_dir):
            if not fname.endswith(".conf"):
                continue
            path = os.path.join(sites_enabled_dir, fname)
            lines = read_file(path)
            if not lines:
                continue
            for raw in lines:
                line = raw.strip()
                if not line or line.startswith("#"):
                    continue
                lower = line.lower()
                if lower.startswith("documentroot"):
                    # 예: DocumentRoot /var/www/html
                    parts = line.split(None, 1)
                    if len(parts) == 2:
                        root_path = parts[1].strip().strip('"').strip("'")
                        docroots.add(root_path)
    else:
        content.append(f"  - {sites_enabled_dir} 디렉터리를 찾을 수 없어, 가상호스트 설정을 확인하지 못함")

    if docroots:
        content.append("  - 다음 경로들을 DocumentRoot 로 파악함:")
        for dr in sorted(docroots):
            content.append(f"      * {dr}")
    else:
        content.append("  - /etc/apache2/sites-enabled/*.conf 에서 DocumentRoot 지시자를 찾지 못했음")
        # Ubuntu 기본값 추정 (가장 일반적인 경우)
        guessed = "/var/www/html"
        content.append(f"  - Ubuntu 기본값을 기준으로 DocumentRoot 를 '{guessed}' 로 추정하여 manual 디렉터리를 점검함")
        docroots.add(guessed)

    content.append("")
    content.append("  [참고]")
    content.append("  - /etc/apache2 하위는 Apache 설정 파일 위치이며, 실제 웹으로 노출되는 경로는")
    content.append("    /var/www, /srv, /usr/local/apache2/htdocs 등과 같은 DocumentRoot 임")
    content.append("  - 따라서 U-38 점검에서는 /etc/apache2 자체가 아니라,")
    content.append("    DocumentRoot 를 기준으로 한 manual 디렉터리 존재 여부를 확인함")
    content.append("")

    # -----------------------------------------------------
    # 3. 각 DocumentRoot 기준으로 manual 디렉터리 경로 구성
    # -----------------------------------------------------
    content.append("3) DocumentRoot 기준 manual 디렉터리 존재 여부 확인")

    candidate_manual_paths = set()

    for dr in docroots:
        # 1) DocumentRoot/manual
        candidate_manual_paths.add(os.path.join(dr, "manual"))

        # 2) DocumentRoot 가 .../htdocs 인 경우, Apache_home/manual 도 함께 확인
        base_name = os.path.basename(dr.rstrip("/"))
        if base_name == "htdocs":
            apache_home = os.path.dirname(dr.rstrip("/"))
            candidate_manual_paths.add(os.path.join(apache_home, "manual"))

    if not candidate_manual_paths:
        content.append("  - manual 디렉터리를 점검할 대상 경로를 구성하지 못했음")
        content.append("")
        content.append("  [판단]")
        content.append("  - DocumentRoot 기반으로 manual 디렉터리 경로를 구성하지 못해,")
        content.append("    불필요한 manual 디렉터리 존재 여부를 자동으로 확인하기 어려움")
        content.append("")
        content.append("  - 권장값 : Apache 문서 루트 및 Apache_home 하위에 manual 디렉터리가 존재하지 않는 상태")
        content.append("  - 현재값 : 점검 대상 경로를 구성하지 못해 상태를 확인할 수 없음")
        content.append("  ⇒ 수동으로 Apache 문서 루트 및 Apache_home 하위 manual 디렉터리 존재 여부를 점검할 필요가 있음")
        overall_status = "참고(수동 점검 필요)"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("  - 다음 경로들을 manual 디렉터리 점검 대상으로 사용함:")
    for p in sorted(candidate_manual_paths):
        content.append(f"      * {p}")
    content.append("")

    existing_manual_dirs = []
    checked_paths = []  # (path, exists 여부) 요약용

    for p in sorted(candidate_manual_paths):
        if os.path.isdir(p):
            existing_manual_dirs.append(p)
            checked_paths.append((p, True))
            content.append(f"  - 경로 존재 : {p}  (디렉터리 존재)")
        else:
            checked_paths.append((p, False))
            content.append(f"  - 경로 없음 : {p}  (디렉터리 미존재)")
    content.append("")

    # -----------------------------------------------------
    # 4. 권장값 vs 현재값 + 최종 판단
    # -----------------------------------------------------
    content.append("4) 권장값 vs 현재값 정리 및 최종 판단")

    if existing_manual_dirs:
        content.append("  [판단]")
        content.append("  - Apache 웹 서비스가 동작 중이고, 아래와 같은 manual 디렉터리가 실제로 존재함:")
        for p in existing_manual_dirs:
            content.append(f"      * {p}")
        content.append("")
        content.append("  - 권장값 : Apache 설치 시 기본으로 생성되는 불필요한 manual 디렉터리 및 파일이")
        content.append("            문서 루트 또는 Apache_home 하위에 존재하지 않는 상태")
        content.append("  - 현재값 : 위에서 확인한 경로에 manual 디렉터리가 남아 있어,")
        content.append("            해당 경로를 통해 Apache 매뉴얼 및 시스템 관련 정보가 노출될 수 있는 상태")
        content.append("")
        content.append("  ⇒ 기본 manual 디렉터리가 제거되지 않은 것으로 판단하여 U-38 항목을 '취약'으로 판단함")
        content.append("")
        content.append("  - 이번 점검에서 실제로 확인한 manual 디렉터리 경로 요약:")
        for p, exists in checked_paths:
            status = "존재" if exists else "미존재"
            content.append(f"      * {p} ({status})")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")
    else:
        content.append("  [판단]")
        content.append("  - Apache 웹 서비스가 동작 중이지만, 점검 대상 DocumentRoot 기준 manual 디렉터리가 발견되지 않음")
        content.append("")
        content.append("  - 권장값 : Apache 설치 시 기본으로 생성되는 불필요한 manual 디렉터리 및 파일이 제거된 상태")
        content.append("  - 현재값 : DocumentRoot 및 (필요시) Apache_home 기준 manual 경로에 해당 디렉터리가 존재하지 않음")
        content.append("")
        content.append("  ⇒ 기본 manual 디렉터리가 남아 있지 않은 것으로 판단하여 U-38 항목을 '양호'로 판단함")
        content.append("")
        content.append("  - 이번 점검에서 실제로 확인한 manual 디렉터리 경로 요약:")
        for p, exists in checked_paths:
            status = "존재" if exists else "미존재"
            content.append(f"      * {p} ({status})")
        overall_status = "양호"
        content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-39 : 웹서비스 링크 사용금지 (FollowSymLinks 사용 여부)
# ---------------------------------------------------------
def check_u39_apache_symlink_restriction():
    """
    [U-39] 웹서비스 링크 사용금지 점검

    - Apache 설정의 <Directory> 블록에서 Options 지시자에 FollowSymLinks 가 포함되어 있는지 확인
    - FollowSymLinks 옵션이 하나라도 사용되고 있다면 '취약'
    - 어떤 Directory에서도 FollowSymLinks 를 사용하지 않는다면 '양호'
    - Apache 웹 서비스를 사용하지 않을 경우 '양호(해당 없음)'
    """
    title = "[U-39] 웹서비스 링크 사용금지"
    content = []
    overall_status = None
    print("  → [U-39] 웹서비스 링크 사용금지 점검 중...")

    # -----------------------------------------------------
    # 0. 제목/설명 블록
    # -----------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 심볼릭 링크(FollowSymLinks), aliases 사용 제한 여부 점검")
    content.append("점검목적 : 무분별한 심볼릭 링크, aliases 사용을 제한하여 시스템 권한 탈취를 방지하기 위함")
    content.append("보안위협 : 웹 루트 폴더(DocumentRoot)에 시스템 상위 디렉터리(/ 등)를 심볼릭 링크로 연결한 경우,")
    content.append("           디렉터리 인덱싱 기능이 차단되어 있어도 심볼릭 링크를 통해 상위 디렉터리 열람이 가능할 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : Apache 설정의 <Directory> 블록 Options 지시자에서 FollowSymLinks 옵션을 사용하지 않는 경우")
    content.append("  - 취약 : Apache 설정의 <Directory> 블록 Options 지시자에 FollowSymLinks 옵션이 하나라도 포함된 경우")
    content.append("")
    content.append("점검 절차(스크립트 기준) :")
    content.append("  1) apache2 서비스 동작 여부 확인")
    content.append("  2) /etc/apache2/apache2.conf 파일에서 <Directory> 블록들을 파싱")
    content.append("  3) 각 <Directory> 블록의 Options 지시자에서 FollowSymLinks 토큰 존재 여부 확인")
    content.append("     - 예: Options Indexes FollowSymLinks")
    content.append("     - FollowSymLinks 가 하나라도 발견되면 '취약', 전혀 없으면 '양호'로 판단")
    content.append("")
    content.append("<판단근거>")

    # -----------------------------------------------------
    # 1. Apache 서비스 동작 여부 확인
    # -----------------------------------------------------
    content.append("1) Apache 웹 서버(apache2) 서비스 동작 여부 확인")

    web_running = False
    svc = "apache2"
    svc_status = None

    try:
        result = subprocess.run(
            ["systemctl", "is-active", svc],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        svc_status = (result.stdout or "").strip()
        content.append(f"  - systemctl is-active {svc} → '{svc_status}'")
        if svc_status == "active":
            web_running = True
    except Exception as e:
        svc_status = f"error: {e}"
        content.append(f"  - systemctl is-active {svc} 실행 중 예외 발생: {e}")

    if not web_running:
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2 서비스가 'active' 상태가 아니므로, 이 서버는 Apache 웹 서비스를 사용하지 않는 것으로 간주함")
        content.append("  - 웹서비스가 동작하지 않으므로, 웹을 통해 심볼릭 링크(FollowSymLinks)가 악용될 가능성은 없음")
        content.append("")
        content.append("  - 권장값 : 웹 서비스를 사용하지 않거나, 사용하더라도 Options 에서 FollowSymLinks 를 사용하지 않는 상태")
        content.append(f"  - 현재값 : apache2 서비스 상태 = '{svc_status}' (웹서비스 미구동)")
        content.append("  ⇒ U-39 항목은 '양호(해당 없음)'으로 판단함")
        overall_status = "양호(해당 없음)"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append("  - systemctl is-active apache2 결과가 'active'이므로, 이 서버는 Apache 웹 서비스를 제공 중임")
    content.append("  - 따라서 Apache 설정 파일(apache2.conf)의 <Directory> 블록에서 FollowSymLinks 사용 여부를 점검함")
    content.append("")

    # -----------------------------------------------------
    # 2. /etc/apache2/apache2.conf 존재 여부 확인
    # -----------------------------------------------------
    content.append("2) Apache 메인 설정 파일(/etc/apache2/apache2.conf) 존재 여부 확인")

    conf_path = "/etc/apache2/apache2.conf"
    if not os.path.exists(conf_path):
        content.append(f"  - {conf_path} 파일을 찾을 수 없음")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache 웹 서버는 동작 중이지만, 기본 메인 설정 파일(apache2.conf)을 찾지 못하여")
        content.append("    <Directory> 블록의 Options 지시자(FollowSymLinks) 사용 여부를 자동으로 확인할 수 없음")
        content.append("")
        content.append("  - 권장값 : Apache 메인 설정 파일이 표준 경로에 존재하며,")
        content.append("            <Directory> 블록 Options 에서 FollowSymLinks 를 사용하지 않는 상태")
        content.append("  - 현재값 : Apache 메인 설정 파일 경로를 확인할 수 없어, FollowSymLinks 사용 여부를 판단할 수 없는 상태")
        content.append("  ⇒ 보수적으로 수동 점검이 필요한 상태로 간주함 (취약 취급)")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append(f"  - {conf_path} 파일을 발견함")
    content.append("")

    # -----------------------------------------------------
    # 3. apache2.conf 내 <Directory> 블록 파싱
    # -----------------------------------------------------
    content.append("3) apache2.conf 내 <Directory> 블록 분석 (Options / FollowSymLinks 사용 여부)")

    lines = read_file(conf_path)
    if not lines:
        content.append(f"  - {conf_path} 파일을 읽지 못했거나, 내용이 비어 있음")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache 메인 설정 파일 내용을 읽지 못해, FollowSymLinks 사용 여부를 확인할 수 없음")
        content.append("")
        content.append("  - 권장값 : apache2.conf 내용을 통해 <Directory> 블록의 Options 설정을 명확히 확인 가능한 상태")
        content.append("  - 현재값 : apache2.conf 내용을 읽지 못하여 Options / FollowSymLinks 여부를 판단할 수 없는 상태")
        content.append("  ⇒ 수동 점검이 필요한 상태로 간주함 (취약 취급)")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    dir_start_pattern = re.compile(r'<Directory\s+"?([^">]+)"?\s*>', re.IGNORECASE)
    dir_end_pattern = re.compile(r'</Directory\s*>', re.IGNORECASE)

    directory_infos = []  # { path, options_tokens, options_lines }
    in_dir = False
    current_dir = None
    info = None

    for raw in lines:
        line = raw.strip()

        if not in_dir:
            m_start = dir_start_pattern.search(line)
            if m_start:
                current_dir = m_start.group(1)
                in_dir = True
                info = {
                    "path": current_dir,
                    "file": conf_path,
                    "options_tokens": [],
                    "options_lines": [],
                }
            continue
        else:
            # 디렉터리 블록 종료 체크
            if dir_end_pattern.search(line):
                directory_infos.append(info)
                in_dir = False
                current_dir = None
                info = None
                continue

            if not line or line.startswith("#"):
                continue

            lower = line.lower()
            if lower.startswith("options"):
                info["options_lines"].append(line)
                parts = line.split(None, 1)
                if len(parts) == 2:
                    opts_part = parts[1]
                    tokens = opts_part.split()
                    info["options_tokens"].extend(tokens)

    if not directory_infos:
        content.append("  - apache2.conf 내에서 어떤 <Directory> 블록도 발견되지 않음")
        content.append("")
        content.append("  [판단]")
        content.append("  - <Directory> 블록이 없어 디렉터리별 Options 설정(FollowSymLinks 포함)을 명시적으로 제어하지 않고 있음")
        content.append("")
        content.append("  - 권장값 : <Directory> 블록을 통해 각 디렉터리별로 Options 를 명확히 설정하고,")
        content.append("            FollowSymLinks 와 같은 위험 옵션 사용 여부를 통제하는 상태")
        content.append("  - 현재값 : <Directory> 블록이 없어 FollowSymLinks 사용 여부를 자동 점검하기 어려운 상태")
        content.append("  ⇒ 수동으로 전체 Apache 설정을 점검할 필요가 있어, 참고(수동 점검 필요) 상태로 간주함")
        overall_status = "참고(수동 점검 필요)"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # -----------------------------------------------------
    # 4. FollowSymLinks 사용 여부 분석
    # -----------------------------------------------------
    content.append("  - apache2.conf 내에서 발견된 <Directory> 블록 요약:")
    for d in directory_infos:
        content.append(f"      * 디렉터리: {d['path']}")
        if d["options_lines"]:

            for ol in d["options_lines"]:
                content.append(f"          - Options: {ol}")
        else:
            content.append("          - Options: (명시적 설정 없음)")
    content.append("")

    dirs_with_followsymlinks = []

    for d in directory_infos:
        tokens_lower = [t.lower() for t in d["options_tokens"]]
        # FollowSymLinks / +FollowSymLinks 모두 감지
        if any(t == "followsymlinks" or t == "+followsymlinks" for t in tokens_lower):
            dirs_with_followsymlinks.append(d)

    content.append("4) FollowSymLinks 옵션 사용 여부 분석")

    if dirs_with_followsymlinks:
        content.append("  - 다음 <Directory> 블록에서 Options 지시자에 FollowSymLinks 가 사용되고 있음:")
        for d in dirs_with_followsymlinks:
            content.append(f"      * 디렉터리: {d['path']} (파일: {d['file']})")
            for ol in d["options_lines"]:
                content.append(f"          - 해당 Options 설정: {ol}")
        content.append("")
        content.append("  [판단]")
        content.append("  - 위와 같이 하나 이상의 디렉터리에서 Options 지시자에 FollowSymLinks 옵션이 포함되어 있음")
        content.append("")
        content.append("  - 권장값 : Apache 설정의 <Directory> 블록 Options 에서 FollowSymLinks 를 사용하지 않는 상태")
        content.append("  - 현재값 : 다음 디렉터리들에서 FollowSymLinks 옵션이 사용되고 있음")
        for d in dirs_with_followsymlinks:
            content.append(f"      * {d['path']} (Options: {', '.join(d['options_tokens']) or '미지정'})")
        content.append("")
        content.append("  ⇒ 심볼릭 링크를 통한 상위 디렉터리 접근 및 시스템 권한 탈취 가능성이 존재하므로")
        content.append("     U-39 항목을 '취약'으로 판단함")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")
    else:
        content.append("  - apache2.conf 내 <Directory> 블록 Options 지시자에서 FollowSymLinks 옵션을 사용한 사례가 발견되지 않음")
        content.append("")
        content.append("  [판단]")
        content.append("  - 권장값 : Apache 설정의 <Directory> 블록 Options 에서 FollowSymLinks 를 사용하지 않는 상태")
        content.append("  - 현재값 : 확인한 모든 <Directory> 블록 Options 에서 FollowSymLinks 옵션이 사용되지 않음")
        content.append("")
        content.append("  ⇒ 심볼릭 링크를 통한 상위 디렉터리 접근 위험을 줄이기 위해 FollowSymLinks 사용을 제한한 상태로,")
        content.append("     U-39 항목을 '양호'로 판단함")
        overall_status = "양호"
        content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-40 : 웹서비스 파일 업로드 및 다운로드 제한
# ---------------------------------------------------------
def check_u40_apache_file_upload_download_limit():
    """
    [U-40] 웹서비스 파일 업로드 및 다운로드 제한 점검

    - Apache2 웹서버(apache2)가 동작 중인지 확인
    - /etc/apache2/apache2.conf 및 관련 conf 파일들에서 LimitRequestBody 지시자 검색
    - LimitRequestBody 값이 설정되어 있는지, 얼마로 설정되어 있는지 분석
      * 설정 없음 → 제한 없음으로 간주 (취약)
      * 설정 있음 → 권장값(5,000,000 byte ≒ 5MB)과 비교하여 양호/취약 판단
    """
    import glob

    title = "[U-40] 웹서비스 파일 업로드 및 다운로드 제한"
    content = []
    overall_status = None
    print("  → [U-40] 웹서비스 파일 업로드 및 다운로드 제한 점검 중...")

    # -----------------------------------------------------
    # 0. 제목/설명 블록
    # -----------------------------------------------------
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 파일 업로드 및 다운로드의 사이즈 제한 여부 점검")
    content.append("점검목적 : 기반시설 특성상 원칙적으로 파일 업로드 및 다운로드를 금지하지만,")
    content.append("           불가피하게 필요한 경우 용량 사이즈를 제한하여 불필요한 업/다운로드를 방지하고")
    content.append("           서버 과부하 예방 및 자원 효율적 관리를 위함")
    content.append("보안위협 : 악의적 사용자가 대용량 파일을 반복 업로드하거나 웹 쉘 업로드 공격 등을 수행할 경우,")
    content.append("           서버 자원 고갈 및 시스템 권한 탈취 위험이 존재함")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : Apache 설정에서 파일 업로드 및 다운로드 용량을 제한한 경우")
    content.append("           (예: LimitRequestBody 5,000,000 byte 이하로 설정)")
    content.append("  - 취약 : Apache 설정에서 파일 업로드 및 다운로드 용량을 제한하지 않은 경우")
    content.append("")
    content.append("점검 절차(스크립트 기준) :")
    content.append("  1) apache2 서비스 동작 여부 확인")
    content.append("  2) /etc/apache2/apache2.conf 및 관련 설정 파일에서 LimitRequestBody 지시자 검색")
    content.append("  3) LimitRequestBody 값이 존재하는지, 값이 얼마인지 분석")
    content.append("     - 설정 없음 → 제한 없음으로 간주 (취약)")
    content.append("     - 설정 있음 → 값과 권장값(5,000,000 byte ≒ 5MB) 비교")
    content.append("")
    content.append("<판단근거>")

    # 권장 최대 업로드/다운로드 크기 (byte 단위, 약 5MB)
    recommended_max = 5_000_000

    # -----------------------------------------------------
    # 1. Apache 서비스 동작 여부 확인
    # -----------------------------------------------------
    content.append("1) Apache 웹 서버(apache2) 서비스 동작 여부 확인")

    web_running = False
    svc = "apache2"
    svc_status = None

    try:
        result = subprocess.run(
            ["systemctl", "is-active", svc],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        svc_status = (result.stdout or "").strip()
        content.append(f"  - systemctl is-active {svc} → '{svc_status}'")
        if svc_status == "active":
            web_running = True
    except Exception as e:
        svc_status = f"error: {e}"
        content.append(f"  - systemctl is-active {svc} 실행 중 예외 발생: {e}")

    if not web_running:
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2 서비스가 'active' 상태가 아니므로, 이 서버는 Apache 웹 서비스를 사용하지 않는 것으로 간주함.")
        content.append("  - 웹서비스를 통한 파일 업로드/다운로드가 발생하지 않으므로,")
        content.append("    U-40 항목의 파일 업로드/다운로드 용량 제한과 직접적인 관련이 없음.")
        content.append("")
        content.append("  - 권장값 : 웹 서비스를 사용하지 않거나, 사용 시 LimitRequestBody 등으로 파일 크기를 제한한 상태")
        content.append(f"  - 현재값 : apache2 서비스 상태 = '{svc_status}' (웹서비스 미구동)")
        content.append("  ⇒ 이 서버는 웹서비스를 제공하지 않으므로, U-40 항목을 '양호(해당 없음)'으로 판단함.")
        overall_status = "양호(해당 없음)"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append("  - systemctl is-active apache2 결과가 'active'이므로, 이 서버는 Apache 웹 서비스를 제공 중임.")
    content.append("  - 따라서 Apache 설정 파일에서 LimitRequestBody 지시자 설정 여부를 점검함.")
    content.append("")

    # -----------------------------------------------------
    # 2. Apache 설정 파일 목록 수집
    # -----------------------------------------------------
    content.append("2) LimitRequestBody 설정을 점검할 Apache 설정 파일 목록 수집")

    conf_files = []

    main_conf = "/etc/apache2/apache2.conf"
    if os.path.exists(main_conf):
        conf_files.append(main_conf)
        content.append(f"  - 메인 설정 파일 발견: {main_conf}")
    else:
        content.append(f"  - 메인 설정 파일 {main_conf} 를 찾을 수 없음")

    # sites-enabled/*.conf
    for path in glob.glob("/etc/apache2/sites-enabled/*.conf"):
        conf_files.append(path)

    # conf-enabled/*.conf
    for path in glob.glob("/etc/apache2/conf-enabled/*.conf"):
        conf_files.append(path)

    # 중복 제거
    conf_files = sorted(set(conf_files))

    if conf_files:
        content.append("  - 이번 점검에서 LimitRequestBody 지시자를 검색할 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
    else:
        content.append("  - 검색 대상 Apache 설정 파일을 하나도 찾지 못함")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache 웹 서버는 동작 중이지만, apache2.conf 및 관련 conf 파일들을 찾지 못하여")
        content.append("    LimitRequestBody 설정 여부를 자동으로 확인할 수 없음.")
        content.append("")
        content.append("  - 권장값 : Apache 설정 파일이 표준 경로에 존재하고, LimitRequestBody 로 파일 크기 제한을 설정한 상태")
        content.append("  - 현재값 : Apache 설정 파일 경로를 확인할 수 없어, 업로드/다운로드 용량 제한 설정 여부를 판단할 수 없는 상태")
        content.append("  ⇒ 보수적으로 수동 점검이 필요한 상태로 간주하여 '취약'으로 판단함.")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")

    # -----------------------------------------------------
    # 3. LimitRequestBody 지시자 검색 및 값 수집
    # -----------------------------------------------------
    content.append("3) Apache 설정 파일 내 LimitRequestBody 지시자 검색 및 값 분석")

    limit_entries = []  # {file, raw_line, value(int or None)}
    value_parse_error = False

    limit_pattern = re.compile(r'^\s*LimitRequestBody\s+(\S+)', re.IGNORECASE)

    for path in conf_files:
        lines = read_file(path)
        if not lines:
            content.append(f"  - {path}: 읽기 실패 또는 내용 없음")
            continue

        found_in_file = False
        for raw in lines:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue

            m = limit_pattern.match(line)
            if m:
                found_in_file = True
                val_str = m.group(1)
                val_int = None
                try:
                    val_int = int(val_str)   # 정수로 파싱 (byte 단위)
                except ValueError:
                    value_parse_error = True

                limit_entries.append({
                    "file": path,
                    "raw_line": raw.rstrip(),
                    "value": val_int,
                    "raw_value": val_str,
                })

        if found_in_file:
            content.append(f"  - {path}: LimitRequestBody 지시자 발견")

    if not limit_entries:
        content.append("  - 어떤 설정 파일에서도 LimitRequestBody 지시자를 발견하지 못함")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache 웹 서버는 동작 중이지만, LimitRequestBody 지시자가 어디에도 설정되어 있지 않음.")
        content.append("  - 이는 파일 업로드 및 다운로드 요청 본문 크기에 대해 Apache 레벨에서 별도의 제한을 두지 않은 상태로 해석됨.")
        content.append("")
        content.append("  - 권장값 : LimitRequestBody 지시자를 사용하여 업로드/다운로드 파일 크기를 제한")
        content.append("             (예: LimitRequestBody 5000000  # 약 5MB)")
        content.append("  - 현재값 : Apache 설정 내에 LimitRequestBody 지시자가 존재하지 않아, 업로드/다운로드 용량 제한이 설정되지 않은 상태")
        content.append("  ⇒ 파일 업로드 및 다운로드에 대한 용량 제한이 없으므로 U-40 항목을 '취약'으로 판단함.")
        content.append("")
        content.append("5) 이번 점검에서 LimitRequestBody 지시자를 검색한 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # LimitRequestBody 지시자가 하나 이상 있는 경우, 값 분석
    content.append("  - 다음과 같은 LimitRequestBody 설정을 발견함:")
    for e in limit_entries:
        content.append(f"      * 파일: {e['file']}")
        content.append(f"        - 원본 설정: {e['raw_line']}")

    any_unlimited = False      # 0 또는 매우 큰 값 등
    any_over_recommended = False
    all_good = True

    for e in limit_entries:
        val = e["value"]
        if val is None:
            value_parse_error = True
            all_good = False
            continue

        if val == 0:
            any_unlimited = True
            all_good = False
        elif val > recommended_max:
            any_over_recommended = True
            all_good = False

    content.append("")

    # -----------------------------------------------------
    # 4. 최종 판단 (권장값 vs 현재값)
    # -----------------------------------------------------
    content.append("4) LimitRequestBody 값에 따른 최종 판단")

    if value_parse_error:
        content.append("  - 일부 LimitRequestBody 설정 값은 숫자로 파싱할 수 없는 형태였음.")
        content.append("    (예: 상수, 변수, 잘못된 값 등) → 자동 판단이 어려워 수동 점검 필요")

    if any_unlimited or any_over_recommended or value_parse_error:
        # 취약 케이스
        content.append("  [판단]")
        if any_unlimited:
            content.append("  - LimitRequestBody 값이 0으로 설정된 항목이 있어, 요청 본문 크기에 대한 제한이 없는 상태임.")
        if any_over_recommended:
            content.append(f"  - LimitRequestBody 값이 권장값({recommended_max} byte ≒ 5MB)를 초과하는 항목이 있음.")
        if value_parse_error:
            content.append("  - 일부 설정 값은 숫자 파싱 실패로 인해 정확한 제한 크기를 확인할 수 없음.")

        content.append("")
        content.append(f"  - 권장값 : LimitRequestBody 지시자를 사용하여 업로드/다운로드 파일 크기를 {recommended_max} byte(≈ 5MB) 이하로 제한")
        summary_vals = []
        for e in limit_entries:
            if e["value"] is None:
                summary_vals.append(f"{e['raw_value']}(파싱 실패)")
            else:
                summary_vals.append(str(e["value"]))
        content.append(f"  - 현재값 : Apache 설정에서 사용 중인 LimitRequestBody 값들 = {', '.join(summary_vals)}")
        content.append("  ⇒ 일부 또는 전체 설정이 권장값에 비해 과도하거나, 제한이 없거나, 파싱 불가한 값이 포함되어 있어")
        content.append("     U-40 항목을 '취약'으로 판단함.")
        content.append("")
        content.append("5) 이번 점검에서 LimitRequestBody 지시자를 검색한 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")
    else:
        # 모든 값이 1 이상이고 recommended_max 이하 → 양호
        content.append("  [판단]")
        content.append("  - 발견된 모든 LimitRequestBody 설정 값이 1 이상이며, 권장값(5,000,000 byte ≒ 5MB) 이하로 설정되어 있음.")
        content.append("")
        content.append(f"  - 권장값 : LimitRequestBody 지시자를 사용하여 업로드/다운로드 파일 크기를 {recommended_max} byte(≈ 5MB) 이하로 제한")
        summary_vals = ", ".join(str(e["value"]) for e in limit_entries if e["value"] is not None)
        content.append(f"  - 현재값 : Apache 설정에서 사용 중인 LimitRequestBody 값들 = {summary_vals}")
        content.append("  ⇒ 파일 업로드 및 다운로드에 대해 Apache 레벨에서 적절한 용량 제한을 설정한 상태로 판단되며,")
        content.append("     U-40 항목을 '양호'로 판단함.")
        content.append("")
        content.append("5) 이번 점검에서 LimitRequestBody 지시자를 검색한 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
        overall_status = "양호"
        content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)

# ---------------------------------------------------------
# U-41 : 웹서비스 영역의 분리 (DocumentRoot 분리 여부)
# ---------------------------------------------------------
def check_u41_apache_documentroot_separation():
    """
    [U-41] 웹서비스 영역의 분리 (DocumentRoot 분리 여부 점검)

    - Apache2 웹 서버(apache2)가 동작 중인지 확인
    - /etc/apache2/apache2.conf 및 /etc/apache2/sites-enabled/*.conf,
      /etc/apache2/conf-enabled/*.conf 에서 DocumentRoot 지시자를 검색
    - DocumentRoot 값이 OS 루트/시스템 디렉터리와 분리된 별도 디렉터리인지 분석
    """
    import glob

    title = "[U-41] 웹서비스 영역의 분리 (DocumentRoot 분리 여부)"
    content = []
    overall_status = None
    print("  → [U-41] 웹서비스 영역의 분리 (DocumentRoot 분리 여부) 점검 중...")

    # -------------------------------
    # 0. 설명 블록
    # -------------------------------
    content.append("[U-41] 웹서비스 영역의 분리 (DocumentRoot 분리 여부)")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 웹 서버의 루트 디렉터리(DocumentRoot)와 OS의 루트/시스템 디렉터리를 다르게 지정하였는지 점검")
    content.append("점검목적 : 웹 서비스 영역과 시스템 영역을 분리하여, 웹 서비스 침해가 시스템 영역으로 확장될 가능성을 최소화하기 위함")
    content.append("보안위협 : DocumentRoot가 시스템 디렉터리와 분리되어 있지 않을 경우,")
    content.append("           웹 서비스 해킹 성공 시 OS 영역까지 접근이 가능하여 피해가 확장될 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : DocumentRoot를 별도의 디렉터리(예: /www, /web, /home/www 등)로 지정한 경우")
    content.append("  - 취약 : DocumentRoot를 기본 디렉터리 또는 시스템 디렉터리 하위로 지정한 경우")
    content.append("")
    content.append("점검 절차(스크립트 기준) :")
    content.append("  1) apache2 서비스 동작 여부 확인")
    content.append("  2) /etc/apache2/apache2.conf 및 sites-enabled/conf-enabled 내 모든 DocumentRoot 지시자 수집")
    content.append("  3) DocumentRoot 경로가 시스템 디렉터리와 분리된 별도 디렉터리인지 분석")
    content.append("")
    content.append("<판단근거>")

    # -------------------------------
    # 1. Apache 서비스 동작 여부
    # -------------------------------
    svc = "apache2"
    web_running = False
    svc_status = None

    try:
        result = subprocess.run(
            ["systemctl", "is-active", svc],
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
        )
        svc_status = (result.stdout or "").strip()
        content.append("1) Apache 웹 서버(apache2) 서비스 동작 여부 확인")
        content.append(f"  - systemctl is-active {svc} → '{svc_status}'")
        if svc_status == "active":
            web_running = True
    except Exception as e:
        svc_status = f"error: {e}"
        content.append("1) Apache 웹 서버(apache2) 서비스 동작 여부 확인")
        content.append(f"  - systemctl is-active {svc} 실행 중 예외 발생: {e}")

    if not web_running:
        content.append("")
        content.append("  [판단]")
        content.append("  - apache2 서비스가 'active' 상태가 아니므로, 이 서버는 Apache 웹 서비스를 사용하지 않는 것으로 간주함.")
        content.append("  - 웹 서비스 영역(DocumentRoot) 자체가 운영되지 않으므로, 시스템 영역과의 분리 이슈는 발생하지 않음.")
        content.append("")
        content.append("  - 권장값 : 웹 서비스를 사용하지 않거나, 사용 시 DocumentRoot를 시스템 디렉터리와 분리된 별도의 디렉터리로 지정")
        content.append(f"  - 현재값 : apache2 서비스 상태 = '{svc_status}' (웹서비스 미구동)")
        content.append("  ⇒ 웹서비스가 동작하지 않으므로, U-41 항목을 '양호(해당 없음)'으로 판단함.")
        overall_status = "양호(해당 없음)"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("  [판단]")
    content.append("  - systemctl is-active apache2 결과가 'active'이므로, 이 서버는 Apache 웹 서비스를 제공 중임.")
    content.append("  - 따라서 Apache 설정 파일에서 DocumentRoot가 어디로 지정되어 있는지 점검함.")
    content.append("")

    # -------------------------------
    # 2. Apache 설정 파일 목록 수집
    # -------------------------------
    content.append("2) DocumentRoot 설정을 점검할 Apache 설정 파일 목록 수집")

    conf_files = []
    main_conf = "/etc/apache2/apache2.conf"
    if os.path.exists(main_conf):
        conf_files.append(main_conf)
        content.append(f"  - 메인 설정 파일 발견: {main_conf}")
    else:
        content.append(f"  - 메인 설정 파일 {main_conf} 를 찾을 수 없음")

    for p in glob.glob("/etc/apache2/sites-enabled/*.conf"):
        conf_files.append(p)
    for p in glob.glob("/etc/apache2/conf-enabled/*.conf"):
        conf_files.append(p)

    conf_files = sorted(set(conf_files))

    if conf_files:
        content.append("  - 이번 점검에서 DocumentRoot 지시자를 검색할 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
    else:
        content.append("  - 검색 대상 Apache 설정 파일을 하나도 찾지 못함")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache 웹 서버는 동작 중이지만, apache2.conf 및 관련 conf 파일들을 찾지 못하여")
        content.append("    DocumentRoot 설정 위치를 자동으로 확인할 수 없음.")
        content.append("")
        content.append("  - 권장값 : Apache 설정 파일이 표준 경로에 존재하고, DocumentRoot를 시스템 영역과 분리된 별도 디렉터리로 지정")
        content.append("  - 현재값 : Apache 설정 파일 경로를 확인할 수 없어, DocumentRoot가 어디로 설정되어 있는지 판단할 수 없는 상태")
        content.append("  ⇒ 보수적으로 수동 점검이 필요한 상태로 간주하여 '취약'으로 판단함.")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")

    # -------------------------------
    # 3. DocumentRoot 지시자 검색
    # -------------------------------
    content.append("3) Apache 설정 파일 내 DocumentRoot 지시자 검색 및 경로 수집")

    docroot_pattern = re.compile(r'^\s*DocumentRoot\s+(.+)$', re.IGNORECASE)
    docroots = []  # {file, raw_line, path}

    for path in conf_files:
        lines = read_file(path)
        if not lines:
            content.append(f"  - {path}: 읽기 실패 또는 내용 없음")
            continue

        found_in_file = False
        for raw in lines:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue

            m = docroot_pattern.match(line)
            if m:
                found_in_file = True
                val_str = m.group(1).strip()
                # 따옴표 제거
                if (val_str.startswith('"') and val_str.endswith('"')) or \
                   (val_str.startswith("'") and val_str.endswith("'")):
                    val_str = val_str[1:-1].strip()

                docroots.append({
                    "file": path,
                    "raw_line": raw.rstrip(),
                    "path": val_str,
                })

        if found_in_file:
            content.append(f"  - {path}: DocumentRoot 지시자 발견")

    if not docroots:
        content.append("  - 어떤 설정 파일에서도 DocumentRoot 지시자를 발견하지 못함")
        content.append("")
        content.append("  [판단]")
        content.append("  - Apache 웹 서버는 동작 중이지만, DocumentRoot 지시자가 명시적으로 설정되어 있지 않음.")
        content.append("  - 실제 동작 시 다른 include 파일이나 기본값에 의해 설정될 수 있으나,")
        content.append("    자동 점검 스크립트만으로는 웹 루트 위치를 명확히 특정하기 어려움.")
        content.append("")
        content.append("  - 권장값 : DocumentRoot를 명시적으로 설정하고, 시스템 디렉터리와 분리된 별도 디렉터리(예: /www, /web 등)를 사용")
        content.append("  - 현재값 : DocumentRoot가 어디로 지정되어 있는지 자동으로 확인 불가")
        content.append("  ⇒ 보수적으로 수동 점검이 필요한 상태로 간주하여 '취약'으로 판단함.")
        content.append("")
        content.append("4) 이번 점검에서 DocumentRoot를 검색한 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("  - 다음과 같은 DocumentRoot 설정을 발견함:")
    for d in docroots:
        content.append(f"      * 파일: {d['file']}")
        content.append(f"        - 원본 설정: {d['raw_line']}")
    content.append("")

    # -------------------------------
    # 4. DocumentRoot 경로 분석
    # -------------------------------
    content.append("4) DocumentRoot 경로가 별도 디렉터리인지, 기본/시스템 디렉터리인지 분석")

    # 가이드에서 언급된 기본 DocumentRoot 경로들 (취약 후보)
    default_roots = {
        "/usr/local/apache/htdocs",
        "/usr/local/apache2/htdocs",
        "/var/www/html",
    }

    # OS 시스템/핵심 디렉터리 프리픽스 (취약 후보)
    system_prefixes = [
        "/",        # 루트 전체
        "/etc",
        "/bin",
        "/sbin",
        "/usr",
        "/lib",
        "/boot",
        "/root",
    ]

    # 별도 디렉터리(양호 후보) 상위 이름 예시
    separate_topdirs = {"www", "web", "home", "data", "srv"}

    vulnerable = []
    safe = []

    for d in docroots:
        path = d["path"]
        classification = "unknown"

        # 절대 경로인지 여부
        if not path.startswith("/"):
            classification = "vulnerable"  # 상대 경로 → 위치 불명확 → 보수적으로 취약
        elif path in default_roots:
            classification = "vulnerable"
        else:
            # 최상위 디렉터리 추출
            parts = path.split("/")
            # path: "/var/www/html" → ["", "var", "www", "html"]
            topdir = parts[1] if len(parts) > 1 else ""

            if topdir in separate_topdirs:
                classification = "safe"
            else:
                # 시스템 프리픽스 중 하나에 포함되는지 확인
                if any(path == p or path.startswith(p + "/") for p in system_prefixes):
                    classification = "vulnerable"
                else:
                    # 여기서는 일단 별도 디렉터리에 가깝다고 보고 safe로 분류
                    classification = "safe"

        if classification == "vulnerable":
            vulnerable.append(d)
        else:
            safe.append(d)

    # -------------------------------
    # 5. 최종 판단
    # -------------------------------
    content.append("")
    content.append("5) 권장값과 현재 DocumentRoot 설정 비교를 통한 최종 판단")

    content.append("  - 권장값 :")
    content.append("    · DocumentRoot를 OS 시스템 디렉터리(예: /, /etc, /bin, /sbin, /usr, /lib, /boot, /root 등)와")
    content.append("      분리된 별도의 디렉터리(예: /www, /web, /home/www, /data/www 등)에 지정할 것")
    content.append("    · 가이드에서 제시한 기본 경로(/usr/local/apache/htdocs, /usr/local/apache2/htdocs, /var/www/html 등)는")
    content.append("      별도 디렉터리로 분리하는 것이 바람직함")

    current_paths = ", ".join(sorted(set(d["path"] for d in docroots)))
    content.append(f"  - 현재값 : Apache 설정에서 사용 중인 DocumentRoot 경로들 = {current_paths}")

    if vulnerable:
        content.append("")
        content.append("  [판단]")
        content.append("  - 아래와 같은 DocumentRoot 설정은 기본 경로 또는 시스템 디렉터리 하위로 분류되어,")
        content.append("    웹 서비스 영역과 시스템 영역이 충분히 분리되지 않은 것으로 판단함:")
        for d in vulnerable:
            content.append(f"      * 파일: {d['file']}")
            content.append(f"        - DocumentRoot 경로: {d['path']}")
        content.append("")
        content.append("  ⇒ 웹 서비스 침해 발생 시 OS 영역으로의 확장 가능성이 존재하므로,")
        content.append("     U-41 항목을 '취약'으로 판단함.")
        content.append("")
        content.append("6) 이번 점검에서 DocumentRoot를 검색한 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
        overall_status = "취약"
        content.append(f"[최종 판단] {overall_status}")
    else:
        content.append("")
        content.append("  [판단]")
        content.append("  - 발견된 모든 DocumentRoot 경로가 OS 시스템 디렉터리와 분리된 별도의 디렉터리로 설정된 것으로 판단됨.")
        content.append("  - 예: /www, /web, /home/www, /data/www 등과 같이 서비스 전용 디렉터리를 사용 중인 경우")
        content.append("")
        content.append("  ⇒ 웹 서비스 영역과 시스템 영역이 분리되어 있어,")
        content.append("     웹 서비스 침해 발생 시 OS 영역으로의 확장 가능성을 줄일 수 있는 구성으로 판단됨.")
        content.append("     따라서 U-41 항목을 '양호'로 판단함.")
        content.append("")
        content.append("6) 이번 점검에서 DocumentRoot를 검색한 설정 파일 목록:")
        for p in conf_files:
            content.append(f"      * {p}")
        overall_status = "양호"
        content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)








def check_u44_abc():
    u44_content = []
    u44_content.append(" [U-44] root 이외의 UID가 '0' 금지")
    u44_content.append("점검내용: /etc/passwd에서 root(UID=0) 이외에 UID가 0인 계정 존재 여부 확인\n")
    print_check_start("U-44", "root 이외의 UID가 '0' 금지")

    PASSWD_FILE = "/etc/passwd"
    uid0_accounts = []

    if os.path.exists(PASSWD_FILE):
        lines = read_file(PASSWD_FILE)

        for line in lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 3:
                continue

            username = parts[0]
            uid_str  = parts[2]

            try:
                uid = int(uid_str)
            except ValueError:
                continue

            if uid == 0 and username != "root":
                uid0_accounts.append((username, uid_str, line))

        u44_content.append("[1] /etc/passwd 파일 점검 결과")

        if uid0_accounts:
            u44_content.append(" - UID=0 이면서 root가 아닌 계정이 존재함 (취약)")
            for acc, uid_str, raw in uid0_accounts:
                u44_content.append(f"   * 계정명: {acc}, UID: {uid_str}")
                u44_content.append(f"     원본 라인: {raw}")
        else:
            u44_content.append(" - UID=0 인 계정은 root 뿐임 (양호)")
    else:
        u44_content.append(f"[!] /etc/passwd 파일이 존재하지 않습니다. (비정상 환경)")

    u44_content.append("\n[2] 종합 판정")
    if uid0_accounts:
        u44_content.append(" - 판정: 취약")
        u44_content.append("   사유: root 이외에 UID=0인 계정이 존재함.")
        u44_content.append("   조치: usermod 명령 또는 /etc/passwd 편집으로 해당 계정 UID를 0이 아닌 값으로 변경하거나, 불필요 계정은 삭제.")
        result_status = "취약"
    else:
        u44_content.append(" - 판정: 양호")
        u44_content.append("   사유: root 이외에 UID=0인 계정이 존재하지 않음.")
        result_status = "양호"

    save_result("[U-44] root 이외의 UID가 '0' 금지", "\n".join(u44_content))

    # 보고서용 데이터 추가
    current_status = ""
    if uid0_accounts:
        current_status = "\n".join([f"  - {acc}: {raw}" for acc, uid_str, raw in uid0_accounts])
    else:
        current_status = "UID=0인 계정은 root뿐임"

    u44_report = {
        "code": "U-44",
        "title": "root 이외의 UID가 '0' 금지",
        "check_content": "/etc/passwd에서 root(UID=0) 이외에 UID가 0인 계정 존재 여부 확인",
        "purpose": "UID=0 권한 집중으로 인한 권한 상승 공격 위험을 방지",
        "risk": "UID=0인 계정이 여러 개 있으면 root 권한을 여럿이 가지므로 권한 관리가 어려워짐",
        "criteria": "root 이외에 UID=0인 계정이 없으면 양호, 있으면 취약",
        "current_status": current_status,
        "result": result_status,
        "action": "UID=0인 추가 계정을 찾아 usermod -u <새UID> <계정명>으로 변경하거나 불필요 계정은 삭제"
    }
    add_report(u44_report)

# =========================================================
# U-45 (하) 1.6 root 계정 su 제한
# =========================================================
def check_u45_abc():

    print_check_start("U-45", "root 계정 su 제한")

    u45 = []
    u45.append(" [U-45] root 계정 su 제한")
    u45.append("")
    u45.append("<점검사항>")
    u45.append("점검내용 : su 명령어 사용을 특정 그룹(wheel 등)에만 허용하도록 설정되어 있는지 확인")
    u45.append("점검목적 : 불필요한 권한 상승을 제한하여 시스템 관리자 계정 오용을 방지")
    u45.append("보안위협 : 모든 사용자가 su를 통해 root 권한을 획득할 수 있으면 내부자 또는 악성 계정에 의한 권한 오용 위험이 있음")
    u45.append("")
    u45.append("<점검 방식>")
    u45.append("판단기준 :")
    u45.append("  - 양호 : su 사용이 특정 그룹으로 제한되어 있고 su 파일 권한이 적절히 설정된 경우")
    u45.append("  - 취약 : su 사용이 모든 사용자에게 허용되거나 su 파일 권한/그룹이 권고설정과 다른 경우")
    u45.append("")
    u45.append("점검 절차(스크립트 기준) :")
    u45.append("  1) /etc/group에서 wheel(또는 운영체제별 관리자 그룹) 존재 및 구성원 확인")
    u45.append("  2) /etc/pam.d/su 또는 PAM 설정에서 pam_wheel.so 등으로 제한 여부 확인")
    u45.append("  3) /usr/bin/su 파일의 소유그룹과 권한(예: 4750)을 확인")
    u45.append("")
    u45.append("<판단근거>")
    u45.append("※ 아래 세부 점검 결과를 종합하여 최종 판정함.")
    u45.append("")

    GROUP_FILE = "/etc/group"
    PAM_SU_FILE = "/etc/pam.d/su"
    SU_BINARY = "/usr/bin/su"

    wheel_exists = False
    wheel_members = []
    pam_wheel_ok = False
    su_permission_ok = False
    su_group_ok = False
    su_owner_ok = False

    # 취약/정상 상세 사유 모으는 리스트
    issue_details = []

    # [1] wheel 그룹 및 구성원 점검
    u45.append("[1] wheel 그룹 및 구성원 점검")

    group_lines = read_file(GROUP_FILE)
    for line in group_lines:
        parts = line.strip().split(":")
        if len(parts) < 4:
            continue
        
        group_name = parts[0]
        members = parts[3].split(",") if parts[3] else []

        if group_name == "wheel":
            wheel_exists = True
            wheel_members = [m for m in members if m.strip()]
            if wheel_members:
                u45.append(f"    [✓] wheel 그룹 존재, 구성원: {', '.join(wheel_members)}")
            else:
                u45.append("    [!] wheel 그룹 존재, 구성원 없음 (su 제한 그룹이 실질적으로 사용되지 않음)")
                issue_details.append("wheel 그룹에는 구성원이 없음 → su 제한용 그룹이 실질적으로 사용되지 않음")

    if not wheel_exists:
        u45.append("    [!] wheel 그룹 존재하지 않음 (Ubuntu에서는 일반적으로 sudo 그룹을 사용함)")
        issue_details.append("wheel 그룹이 존재하지 않음 (이 스크립트 기준으로 su 제한 그룹 미구성으로 간주)")

    # [2] PAM su 설정 점검
    u45.append("\n[2] PAM su 설정 점검 (/etc/pam.d/su)")

    if os.path.exists(PAM_SU_FILE):
        pam_lines = grep_file(PAM_SU_FILE, r"pam_wheel\.so")
        if pam_lines:
            u45.append("    [✓] pam_wheel.so 관련 설정 발견")
            for line in pam_lines:
                u45.append(f"        · {line}")
                # group=wheel 또는 use_id 등 제한 관련 옵션 확인
                if "group=wheel" in line or "use_id" in line:
                    pam_wheel_ok = True
            if not pam_wheel_ok:
                u45.append("    [!] pam_wheel.so가 사용되지만 group=wheel 등의 제한 옵션이 명시되어 있지 않음")
                issue_details.append("/etc/pam.d/su에 pam_wheel.so는 있으나 group=wheel 등의 제한 옵션이 없음")
        else:
            u45.append("    [!] pam_wheel.so 설정 없음 (모든 사용자 su 가능 설정일 수 있음)")
            issue_details.append("/etc/pam.d/su에 pam_wheel.so 설정이 없어 su 사용이 모든 사용자에게 허용될 가능성")
    else:
        u45.append("    [!] /etc/pam.d/su 파일 없음 (su 제한이 PAM 차원에서 관리되지 않을 수 있음)")
        issue_details.append("/etc/pam.d/su 파일이 없어 su 제한을 PAM으로 제어하지 않는 환경일 수 있음")

    # [3] su 명령어 파일 권한 및 그룹 점검
    u45.append("\n[3] su 명령어 파일 권한 및 그룹 점검")

    if os.path.exists(SU_BINARY):
        try:
            st_su = os.stat(SU_BINARY)
            mode_su = st_su.st_mode & 0o777
            perm_oct_su = f"{mode_su:04o}"
            perm_sym_su = stat.filemode(st_su.st_mode)

            try:
                import grp
                import pwd
                group_name_su = grp.getgrgid(st_su.st_gid).gr_name
                owner_name_su = pwd.getpwuid(st_su.st_uid).pw_name
            except Exception:
                group_name_su = f"GID({st_su.st_gid})"
                owner_name_su = f"UID({st_su.st_uid})"

            u45.append(f"    - su 경로   : {SU_BINARY}")
            u45.append(f"    - su 소유자 : {owner_name_su}")
            u45.append(f"    - su 그룹   : {group_name_su}")
            u45.append(f"    - su 권한   : {perm_sym_su} ({perm_oct_su})")

            # 소유자 root 여부
            if owner_name_su == "root":
                su_owner_ok = True
                u45.append("    [✓] su 소유자 기준 충족: root")
            else:
                u45.append(f"    [!] su 소유자 기준 불충족: root가 아님 (현재: {owner_name_su})")
                issue_details.append(f"/usr/bin/su 소유자가 root가 아님 (현재: {owner_name_su})")

            # 그룹 wheel 여부
            if group_name_su == "wheel":
                su_group_ok = True
                u45.append("    [✓] su 그룹 기준 충족: wheel")
            else:
                u45.append(f"    [!] su 그룹 기준 불충족: wheel이 아님 (현재: {group_name_su})")
                issue_details.append(f"/usr/bin/su 그룹이 wheel이 아님 (현재: {group_name_su})")

            # 권한 4750 여부
            if perm_oct_su == "4750":
                su_permission_ok = True
                u45.append("    [✓] su 권한 기준 충족: 4750")
            else:
                u45.append(f"    [!] su 권한 기준 불충족: 4750이 아님 (현재: {perm_oct_su})")
                # world/group 쓰기 같은 추가 힌트
                perm_issue = []
                if mode_su & 0o002:
                    perm_issue.append("other 쓰기(w) 허용")
                if mode_su & 0o020:
                    perm_issue.append("group 쓰기(w) 허용")
                detail = f"/usr/bin/su 권한이 4750이 아님 (현재: {perm_oct_su}"
                if perm_issue:
                    detail += ", " + ", ".join(perm_issue)
                detail += ")"
                issue_details.append(detail)

        except Exception as e:
            u45.append(f"    - su 파일 정보 조회 중 오류: {e}")
            issue_details.append(f"/usr/bin/su stat 중 오류 발생: {e}")
    else:
        u45.append("    [!] su 명령어 파일이 존재하지 않음 (비정상 환경)")
        issue_details.append("/usr/bin/su 명령어가 존재하지 않음")

    # [4] 최종 판정
    u45.append("\n[4] 최종 판정")

    overall_status = "점검필요"

    if not os.path.exists(SU_BINARY):
        u45.append("    [!] su 명령어가 없어 점검 불가 (환경 자체 점검 필요)")
        overall_status = "점검필요"
    else:
        # "양호" 기준:
        #  - wheel 그룹 존재
        #  - PAM에서 pam_wheel.so로 wheel 제한
        #  - su 파일: root:wheel, 4750
        if wheel_exists and pam_wheel_ok and su_owner_ok and su_group_ok and su_permission_ok:
            u45.append("    [✓] 최종 결과: 양호 — su 사용이 특정 그룹(wheel)으로 제한되어 있으며 파일 권한/소유자 설정도 적절함.")
            overall_status = "양호"
        else:
            u45.append("    [!] 최종 결과: 취약")
            u45.append("        사유(세부):")
            if issue_details:
                for msg in issue_details:
                    u45.append(f"          - {msg}")
            else:
                u45.append("          - su 제한 관련 설정이 가이드에 부합하지 않음(상세 원인 수집 실패)")
            u45.append("        조치 예시:")
            u45.append("          1) wheel 그룹 생성 및 su 사용 허용할 계정 추가")
            u45.append("          2) /etc/pam.d/su 에 pam_wheel.so 설정 추가 (예: auth required pam_wheel.so use_uid group=wheel)")
            u45.append("          3) chgrp wheel /usr/bin/su && chmod 4750 /usr/bin/su && chown root /usr/bin/su")
            overall_status = "취약"

    save_result("[U-45] root 계정 su 제한", "\n".join(u45))

    # 보고서용 구조 추가
    content_str = "\n".join(u45)
    result_status = overall_status
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u45_report = {
        "code": "U-45",
        "title": "root 계정 su 제한",
        "check_content": "su 명령어 사용을 특정 그룹(wheel 등)에만 허용하도록 설정되어 있는지 확인",
        "purpose": "불필요한 권한 상승을 제한하여 관리자 권한 오용 방지",
        "risk": "su가 모든 사용자에게 허용되면 내부자 또는 악성 계정에 의한 권한 오용 가능",
        "criteria": "wheel 등 특정 그룹으로 제한되어 있고 su 파일 권한/그룹이 권고값이면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "ls -l /bin/su /usr/bin/su 2>/dev/null; grep -E 'pam_wheel\\.so' /etc/pam.d/* 2>/dev/null; getent group wheel",
        "result": result_status,
        "reasoning": f"판단 근거: wheel 그룹/PAM 설정/su 파일 소유자·그룹·권한 점검 결과: {observed_snippet}",
        "action": "wheel 그룹 생성 및 pam_wheel.so 설정 추가, /usr/bin/su의 소유자/그룹/권한을 권고값(root:wheel 4750)으로 변경"
    }
    add_report(u45_report)


# ==========================================================
# [U-46] 패스워드 최소 길이 설정 점검
# ==========================================================
def check_u46_abc():
    u46_content = []
    u46_content.append(" [U-46] 패스워드 최소 길이 설정")
    u46_content.append("")
    u46_content.append("<점검사항>")
    u46_content.append("점검내용 : 패스워드 최소 길이가 보안 권고(예: 8자 이상)에 부합하는지 확인")
    u46_content.append("점검목적 : 짧은 비밀번호 사용으로 인한 무차별 대입 공격 위험을 줄임")
    u46_content.append("보안위협 : 최소 길이가 짧으면 비밀번호가 추측되기 쉬워 계정 탈취 위험이 증가함")
    u46_content.append("")
    u46_content.append("<점검 방식>")
    u46_content.append("판단기준 :")
    u46_content.append("  - 양호 : 시스템 전반에서 최소 길이 8자(또는 조직 기준 이상)가 설정된 경우")
    u46_content.append("  - 취약 : 최소 길이 설정이 없거나 권고 값 미만인 경우")
    u46_content.append("")
    u46_content.append("점검 절차(스크립트 기준) :")
    u46_content.append("  1) /etc/security/pwquality.conf 및 PAM 설정에서 minlen 옵션 확인")
    u46_content.append("")
    u46_content.append("<판단근거>")
    u46_content.append("※ 아래에서 읽어낸 실제 설정값을 바탕으로 최종 판정함.")
    u46_content.append("")
    print_check_start("U-46", "패스워드 최소 길이 설정")

    PWQUALITY = "/etc/security/pwquality.conf"
    COMMON_PASSWORD = "/etc/pam.d/common-password"
    LOGIN_DEFS = "/etc/login.defs"

    minlen_pwquality = None
    minlen_pam = None
    minlen_login_defs = None

    # -----------------------------
    # 1) /etc/security/pwquality.conf 확인
    # -----------------------------
    u46_content.append("[1] pwquality.conf 설정 점검")

    if os.path.exists(PWQUALITY):
        lines = read_file(PWQUALITY)
        found = False

        for line in lines:
            line = line.strip()
            if line.startswith("#") or "=" not in line:
                continue

            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip()

            if key == "minlen":
                u46_content.append(f" - minlen = {value}")
                found = True
                if value.isdigit():
                    minlen_pwquality = int(value)

        if not found:
            u46_content.append(" - minlen 설정 없음 (주석이거나 미설정)")
    else:
        u46_content.append(f" - 파일 없음: {PWQUALITY}")

    # -----------------------------
    # 2) /etc/pam.d/common-password 확인
    # -----------------------------
    u46_content.append("\n[2] common-password (PAM) 설정 점검")

    if os.path.exists(COMMON_PASSWORD):
        pam_lines = grep_file(COMMON_PASSWORD, r"pam_pwquality\.so|pam_cracklib\.so")
        if pam_lines:
            for line in pam_lines:
                u46_content.append(f" - {line}")
                options = line.split()
                for opt in options:
                    if opt.startswith("minlen="):
                        try:
                            val = int(opt.split("=", 1)[1])
                            u46_content.append(f"   * minlen(옵션) = {val}")
                            minlen_pam = val
                        except ValueError:
                            u46_content.append(f"   * minlen 값 해석 실패: {opt}")
        else:
            u46_content.append(" - pam_pwquality.so / pam_cracklib.so 설정 없음 (취약 가능)")
    else:
        u46_content.append(f" - 파일 없음: {COMMON_PASSWORD}")

    # -----------------------------
    # 3) /etc/login.defs 확인 (일반 리눅스 호환)
    #    ※ Ubuntu 24.04에서는 실제로는 잘 안 쓰이지만, 가이드 기준으로 같이 점검
    # -----------------------------
    u46_content.append("\n[3] login.defs (PASS_MIN_LEN) 설정 점검")

    if os.path.exists(LOGIN_DEFS):
        defs_lines = grep_file(LOGIN_DEFS, r"PASS_MIN_LEN")
        if defs_lines:
            for line in defs_lines:
                u46_content.append(f" - {line}")
                parts = line.split()
                # 예: PASS_MIN_LEN 8
                if len(parts) >= 2 and parts[0] == "PASS_MIN_LEN":
                    val = parts[1]
                    if val.isdigit():
                        minlen_login_defs = int(val)
        else:
            u46_content.append(" - PASS_MIN_LEN 설정 없음")
    else:
        u46_content.append(f" - 파일 없음: {LOGIN_DEFS}")

    # -----------------------------
    # 4) 종합 판정
    # -----------------------------
    u46_content.append("\n[4] 종합 판정")

    effective_minlen_values = []

    if minlen_pwquality is not None:
        effective_minlen_values.append(("pwquality.conf", minlen_pwquality))
    if minlen_pam is not None:
        effective_minlen_values.append(("common-password(pam)", minlen_pam))
    if minlen_login_defs is not None:
        effective_minlen_values.append(("login.defs", minlen_login_defs))

    if not effective_minlen_values:
        u46_content.append(" - 판정: 취약")
        u46_content.append("   사유: pwquality, PAM, login.defs 어디에도 최소 길이 설정이 존재하지 않음.")
    else:
        # 등록된 값들 중 하나라도 8 이상이면 양호
        max_name, max_val = max(effective_minlen_values, key=lambda x: x[1])
        u46_content.append(" - 확인된 최소 길이 설정들:")
        for name, val in effective_minlen_values:
            u46_content.append(f"   * {name}: {val}자")

        if max_val >= 8:
            u46_content.append("\n - 판정: 양호")
            u46_content.append(f"   사유: 최소 길이 설정 중 최대값이 {max_val}자로 8자 이상임.")
        else:
            u46_content.append("\n - 판정: 취약")
            u46_content.append(f"   사유: 모든 최소 길이 설정 값이 8자 미만임. (최대 {max_val}자)")

    save_result("[U-46] 패스워드 최소 길이 설정", "\n".join(u46_content))

    # 보고서용 구조 추가
    content_str = "\n".join(u46_content)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u46_report = {
        "code": "U-46",
        "title": "패스워드 최소 길이 설정",
        "check_content": "/etc/security/pwquality.conf 및 PAM 설정에서 minlen 옵션 확인",
        "purpose": "짧은 비밀번호 사용에 따른 무차별 대입 공격 위험을 줄임",
        "risk": "최소 길이가 짧으면 비밀번호가 추측되기 쉬워 계정 탈취 위험이 증가",
        "criteria": "시스템 전반에서 최소 길이 8자 이상이면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "grep -E '^minlen' /etc/security/pwquality.conf /etc/pam.d/* 2>/dev/null",
        "result": result_status,
        "reasoning": f"판단 근거: 설정값 확인 결과 요약: {observed_snippet}",
        "action": "minlen 값을 8 이상으로 설정 (pwquality.conf 또는 PAM minlen 옵션 수정)"
    }
    add_report(u46_report)

# =========================================================
# U-47 (중) 1.8 패스워드 최대 사용기간 설정
# =========================================================
def check_u47_abc():

    print_check_start("U-47", "패스워드 최대 사용기간 설정")

    u47 = []
    u47.append(" [U-47] 패스워드 최대 사용기간 설정")
    u47.append("")
    u47.append("<점검사항>")
    u47.append("점검내용 : 패스워드의 최대 사용기간(유효기간)이 적절히 설정되어 있는지 확인")
    u47.append("점검목적 : 주기적 패스워드 변경으로 유출된 비밀번호 장기 사용을 방지")
    u47.append("보안위협 : 패스워드를 장기간 변경하지 않으면 유출 시 장기간 악용될 수 있음")
    u47.append("")
    u47.append("<점검 방식>")
    u47.append("판단기준 :")
    u47.append("  - 양호 : 최대 사용기간이 조직 정책(예: 90일) 이하로 설정된 경우")
    u47.append("  - 취약 : 최대 사용기간이 없거나 권고값을 초과하는 경우")
    u47.append("")
    u47.append("점검 절차(스크립트 기준) :")
    u47.append("  1) /etc/login.defs 및 관련 정책에서 PASS_MAX_DAYS 값 확인")
    u47.append("")
    u47.append("<판단근거>")
    u47.append("")
    u47.append("※ PASS_MAX_DAYS 값을 확인하여 패스워드 최대 사용기간이 90일 이하인지 점검\n")

    LOGIN_DEFS = "/etc/login.defs"
    SHADOW = "/etc/shadow"

    pass_max_days = None
    user_shadow_values = {}

    # ---------------------------------------------------------
    # [1] /etc/login.defs 의 PASS_MAX_DAYS 확인
    # ---------------------------------------------------------
    u47.append("[1] /etc/login.defs 내 PASS_MAX_DAYS 설정 확인")

    if os.path.exists(LOGIN_DEFS):
        lines = read_file(LOGIN_DEFS)
        found = False

        for line in lines:
            if line.strip().startswith("#") or not line.strip():
                continue

            parts = line.split()
            if len(parts) >= 2 and parts[0] == "PASS_MAX_DAYS":
                val = parts[1]
                u47.append(f"    - PASS_MAX_DAYS = {val}")
                found = True
                if val.isdigit():
                    pass_max_days = int(val)

        if not found:
            u47.append("    - PASS_MAX_DAYS 설정 없음 (취약 가능)")
    else:
        u47.append("    - /etc/login.defs 파일 없음 (비정상 환경)")

    # ---------------------------------------------------------
    # [2] /etc/shadow 에서 개별 사용자별 max 사용기간 확인
    # ---------------------------------------------------------
    u47.append("\n[2] /etc/shadow 사용자별 패스워드 최대 사용기간 확인 (필드 5)")

    if os.path.exists(SHADOW):
        shadow_lines = read_file(SHADOW)

        for line in shadow_lines:
            if not line.strip():
                continue

            parts = line.split(":")
            if len(parts) < 6:
                continue

            username = parts[0]
            maxdays = parts[4]  # shadow의 5번째 필드가 password 최대 사용일수

            if maxdays.strip() and maxdays.isdigit():
                user_shadow_values[username] = int(maxdays)

        if user_shadow_values:
            for user, val in user_shadow_values.items():
                u47.append(f"    - {user}: {val}일")
        else:
            u47.append("    - 사용자별 최대 사용기간 정보 없음 (일부 시스템에서는 login.defs만 사용)")
    else:
        u47.append("    - /etc/shadow 파일 없음 (비정상 환경)")

    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u47.append("\n[3] 최종 판정")

    criteria_ok = False

    # PASS_MAX_DAYS 값 기준 적용
    if pass_max_days is not None:
        if pass_max_days <= 90:
            criteria_ok = True
            u47.append(f"    [✓] PASS_MAX_DAYS={pass_max_days} → 기준(90일) 이하 → 양호")
        else:
            u47.append(f"    [!] PASS_MAX_DAYS={pass_max_days} → 기준 초과 → 취약")
    else:
        u47.append("    [!] PASS_MAX_DAYS 설정 없음 → 취약 가능")

    # 사용자 shadow 값도 보조적으로 판단
    if user_shadow_values:
        # 개별 사용자 중 기준을 초과한 값이 있는지 확인
        over_users = [u for u, v in user_shadow_values.items() if v > 90]
        if over_users:
            u47.append(f"    [!] 일부 사용자 maxdays > 90: {', '.join(over_users)} → 취약")
            criteria_ok = False

    # 최종 메시지
    if criteria_ok:
        u47.append("    → 최종 결과: 양호 — 패스워드 최대 사용기간이 적절히 설정됨.")
    else:
        u47.append("    → 최종 결과: 취약")
        u47.append("        조치: /etc/login.defs 에 PASS_MAX_DAYS 90 설정 필요")
        u47.append("              개별 계정은 chage -M 90 사용자명 으로 설정 가능")

    save_result("[U-47] 패스워드 최대 사용기간 설정", "\n".join(u47))

    # 보고서용 구조 추가
    content_str = "\n".join(u47)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u47_report = {
        "code": "U-47",
        "title": "패스워드 최대 사용기간 설정",
        "check_content": "/etc/login.defs 및 /etc/shadow에서 PASS_MAX_DAYS 값 확인",
        "purpose": "주기적 패스워드 변경으로 유출된 비밀번호 장기 사용 방지",
        "risk": "패스워드 장기간 미변경 시 유출 시 장기간 악용 가능",
        "criteria": "PASS_MAX_DAYS가 90일 이하이면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "grep -E '^PASS_MAX_DAYS' /etc/login.defs 2>/dev/null",
        "result": result_status,
        "reasoning": f"판단 근거: PASS_MAX_DAYS 및 사용자별 maxdays 값 요약: {observed_snippet}",
        "action": "PASS_MAX_DAYS를 90 이하로 설정하거나 chage -M 90 사용자명으로 설정"
    }
    add_report(u47_report)

# =========================================================
# U-48 (중) 1.9 패스워드 최소 사용기간 설정
# =========================================================
def check_u48_abc():

    print_check_start("U-48", "패스워드 최소 사용기간 설정")

    u48 = []
    u48.append(" [U-48] 패스워드 최소 사용기간 설정")
    u48.append("")
    u48.append("<점검사항>")
    u48.append("점검내용 : 패스워드 최소 사용기간(변경 후 재사용 금지 기간)이 적절히 설정되어 있는지 확인")
    u48.append("점검목적 : 패스워드 즉시 재설정 및 재사용을 방지하여 보안성 확보")
    u48.append("보안위협 : 최소기간 미설정 시 사용자들이 이전 비밀번호를 반복 사용 가능")
    u48.append("")
    u48.append("<점검 방식>")
    u48.append("판단기준 :")
    u48.append("  - 양호 : 최소 사용기간이 조직 권고에 부합하거나 설정되어 있는 경우")
    u48.append("  - 취약 : 최소 사용기간이 없거나 권고 미준수인 경우")
    u48.append("")
    u48.append("점검 절차(스크립트 기준) :")
    u48.append("  1) /etc/login.defs 및 관련 PAM 설정에서 PASS_MIN_DAYS 값 확인")
    u48.append("")
    u48.append("<판단근거>")
    u48.append("")
    u48.append("※ PASS_MIN_DAYS 값을 확인하여 패스워드 최소 사용기간이 1일 이상인지 점검\n")

    LOGIN_DEFS = "/etc/login.defs"
    SHADOW = "/etc/shadow"

    pass_min_days = None
    user_shadow_minvals = {}

    # ---------------------------------------------------------
    # [1] /etc/login.defs 의 PASS_MIN_DAYS 확인
    # ---------------------------------------------------------
    u48.append("[1] /etc/login.defs 내 PASS_MIN_DAYS 설정 확인")

    if os.path.exists(LOGIN_DEFS):
        lines = read_file(LOGIN_DEFS)
        found = False

        for line in lines:
            if line.strip().startswith("#") or not line.strip():
                continue

            parts = line.split()
            if len(parts) >= 2 and parts[0] == "PASS_MIN_DAYS":
                val = parts[1]
                u48.append(f"    - PASS_MIN_DAYS = {val}")
                found = True
                if val.isdigit():
                    pass_min_days = int(val)

        if not found:
            u48.append("    - PASS_MIN_DAYS 설정 없음 (취약 가능)")
    else:
        u48.append("    - /etc/login.defs 파일 없음 (비정상 환경)")

    # ---------------------------------------------------------
    # [2] /etc/shadow 에서 사용자별 최소 사용기간 확인 (필드 4)
    # ---------------------------------------------------------
    u48.append("\n[2] /etc/shadow 사용자별 패스워드 최소 사용기간 확인 (필드 4)")

    if os.path.exists(SHADOW):
        shadow_lines = read_file(SHADOW)

        for line in shadow_lines:
            if not line.strip():
                continue

            parts = line.split(":")
            if len(parts) < 5:
                continue

            username = parts[0]
            mindays = parts[3]  # shadow의 4번째 필드가 최소 사용기간

            if mindays.strip() and mindays.isdigit():
                user_shadow_minvals[username] = int(mindays)

        if user_shadow_minvals:
            for user, val in user_shadow_minvals.items():
                u48.append(f"    - {user}: {val}일")
        else:
            u48.append("    - 사용자별 최소 사용기간 정보 없음 (login.defs만 적용 가능)")
    else:
        u48.append("    - /etc/shadow 파일 없음 (비정상 환경)")

    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u48.append("\n[3] 최종 판정")

    criteria_ok = False

    # PASS_MIN_DAYS 기준 판정
    if pass_min_days is not None:
        if pass_min_days >= 1:
            criteria_ok = True
            u48.append(f"    [✓] PASS_MIN_DAYS={pass_min_days} → 기준(1일) 이상 → 양호")
        else:
            u48.append(f"    [!] PASS_MIN_DAYS={pass_min_days} → 최소 사용기간 미충족 → 취약")
    else:
        u48.append("    [!] PASS_MIN_DAYS 설정 없음 → 취약 가능")

    # shadow 값도 함께 판단
    if user_shadow_minvals:
        under_users = [u for u, v in user_shadow_minvals.items() if v < 1]
        if under_users:
            u48.append(f"    [!] 일부 사용자 mindays < 1: {', '.join(under_users)} → 취약")
            criteria_ok = False

    # 최종 결과 출력
    if criteria_ok:
        u48.append("    → 최종 결과: 양호 — 패스워드 최소 사용기간이 적절히 설정됨.")
    else:
        u48.append("    → 최종 결과: 취약")
        u48.append("        조치: /etc/login.defs 에 PASS_MIN_DAYS 1 설정 필요")
        u48.append("              개별 계정은 chage -m 1 사용자명 으로 설정 가능")

    save_result("[U-48] 패스워드 최소 사용기간 설정", "\n".join(u48))

    # 보고서용 구조 추가
    content_str = "\n".join(u48)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u48_report = {
        "code": "U-48",
        "title": "패스워드 최소 사용기간 설정",
        "check_content": "/etc/login.defs 및 /etc/shadow에서 PASS_MIN_DAYS 값 확인",
        "purpose": "패스워드 즉시 재설정 및 재사용을 방지",
        "risk": "최소 사용기간 미설정 시 이전 비밀번호 반복 사용 가능",
        "criteria": "PASS_MIN_DAYS가 1 이상이면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "grep -E '^PASS_MIN_DAYS' /etc/login.defs 2>/dev/null",
        "result": result_status,
        "reasoning": f"판단 근거: PASS_MIN_DAYS 및 사용자별 mindays 값 요약: {observed_snippet}",
        "action": "PASS_MIN_DAYS를 1 이상으로 설정하거나 chage -m 1 사용자명으로 설정"
    }
    add_report(u48_report)

# =========================================================
# U-49 (하) 1.10 불필요한 계정 제거
# =========================================================
def check_u49_abc():
    print_check_start("U-49", "불필요한 계정 제거")

    u49 = []
    u49.append(" [U-49] 불필요한 계정 제거")
    u49.append("")
    u49.append("<점검사항>")
    u49.append("점검내용 : 시스템에 존재하는 계정 중 불필요하거나 사용되지 않는 계정이 있는지 확인")
    u49.append("점검목적 : 불필요한 계정으로 인한 권한 오용 및 공격 표면 증가 방지")
    u49.append("보안위협 : 불필요한 계정이 활성화되어 있으면 계정 탈취 등 공격에 악용될 수 있음")
    u49.append("")
    u49.append("<점검 방식>")
    u49.append("판단기준 :")
    u49.append("  - 양호 : 불필요한 계정이 제거되었거나 잠금 처리된 경우")
    u49.append("  - 취약 : 사용하지 않는 계정이 활성화되어 있는 경우")
    u49.append("")
    u49.append("점검 절차(스크립트 기준) :")
    u49.append("  1) /etc/passwd의 로그인 가능 계정 확인")
    u49.append("  2) 로그인 기록/활동 여부 등을 추가로 확인하여 불필요 계정 분류")
    u49.append("")
    u49.append("<판단근거>")
    u49.append("")
    u49.append("※ /etc/passwd 기준으로 로그인 가능한 계정 및 default 계정을 점검하여 불필요 계정 후보를 식별\n")

    PASSWD = "/etc/passwd"

    default_accounts = {"lp", "uucp", "nuucp"}  # 가이드에 언급된 default 계정
    nologin_shells = {"/usr/sbin/nologin", "/usr/bin/nologin", "/sbin/nologin", "/bin/false", "nologin"}

    all_accounts = []
    system_accounts = []
    login_accounts = []  # 로그인 가능한 계정(쉘이 nologin/false가 아님)
    default_accounts_found = []  # lp, uucp, nuucp 존재 여부
    default_login_accounts = []  # default 계정인데 로그인 가능 쉘인 경우 (더 의심)

    # ---------------------------------------------------------
    # [1] /etc/passwd 내 계정 정보 수집
    # ---------------------------------------------------------
    u49.append("[1] /etc/passwd 계정 목록 점검")

    if os.path.exists(PASSWD):
        lines = read_file(PASSWD)

        for line in lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 7:
                continue

            username = parts[0]
            uid_str = parts[2]
            gid_str = parts[3]
            comment = parts[4]
            home = parts[5]
            shell = parts[6]

            try:
                uid = int(uid_str)
            except ValueError:
                continue

            account_info = {
                "user": username,
                "uid": uid,
                "gid": gid_str,
                "home": home,
                "shell": shell,
                "comment": comment,
            }
            all_accounts.append(account_info)

            # 시스템 계정/일반 계정 대략 구분 (Ubuntu 기준 uid<1000는 시스템 계정)
            if uid < 1000 or shell in nologin_shells:
                system_accounts.append(account_info)
            else:
                login_accounts.append(account_info)

            # default 계정 체크
            if username in default_accounts:
                default_accounts_found.append(account_info)
                if shell not in nologin_shells:
                    default_login_accounts.append(account_info)

        u49.append(f"    - 전체 계정 수: {len(all_accounts)}개")
        u49.append(f"    - 시스템/서비스 계정(추정): {len(system_accounts)}개")
        u49.append(f"    - 로그인 가능한 일반 계정(추정): {len(login_accounts)}개")
    else:
        u49.append("    - /etc/passwd 파일이 존재하지 않음 (비정상 환경)")
        save_result("[U-49] 불필요한 계정 제거", "\n".join(u49))
        # passwd 없으면 더 점검 못 하므로 여기서 종료
        # (원하면 return 또는 이후 로직 생략 가능)

    # ---------------------------------------------------------
    # [2] Default 계정 존재 여부 및 상태
    # ---------------------------------------------------------
    u49.append("\n[2] Default 계정(lp, uucp, nuucp 등) 존재 여부 점검")

    if default_accounts_found:
        for acc in default_accounts_found:
            u49.append(f"    - 발견: {acc['user']} (UID={acc['uid']}, SHELL={acc['shell']}, HOME={acc['home']})")
    else:
        u49.append("    - lp/uucp/nuucp default 계정은 존재하지 않음")

    if default_login_accounts:
        u49.append("    - [주의] 로그인 가능한 쉘을 가진 default 계정이 존재함 (불필요 계정일 가능성 높음)")
    else:
        if default_accounts_found:
            u49.append("    - default 계정은 존재하나, 로그인 불가 쉘(nologin/false)로 설정됨")

    # ---------------------------------------------------------
    # [3] 로그인 가능한 일반 계정 목록
    # ---------------------------------------------------------
    u49.append("\n[3] 로그인 가능한 일반 계정(UID ≥ 1000, nologin/false 아님) 목록")

    if login_accounts:
        for acc in login_accounts:
            u49.append(
                f"    - {acc['user']} (UID={acc['uid']}, SHELL={acc['shell']}, HOME={acc['home']}, COMMENT='{acc['comment']}')")
    else:
        u49.append("    - 로그인 가능한 일반 계정이 존재하지 않음 (root만 사용하거나 서비스 계정만 존재할 가능성)")

    # ---------------------------------------------------------
    # [4] 최종 판정
    # ---------------------------------------------------------
    u49.append("\n[4] 최종 판정")

    # 기본 판단 로직 (정확한 '불필요' 여부는 사람이 판단해야 함)
    if not login_accounts and not default_login_accounts:
        u49.append("    [✓] 최종 결과: 양호 — 스크립트 관점에서 로그인 가능한 불필요 계정 후보가 없음.")
        u49.append("        (root 및 nologin/false 쉘의 시스템 계정만 존재하는 것으로 추정됨)")
    elif default_login_accounts:
        u49.append("    [!] 최종 결과: 취약(의심)")
        u49.append("        사유: 로그인 가능한 쉘을 가진 default 계정(lp/uucp/nuucp 등)이 존재함.")
        u49.append("        조치: 해당 계정이 실제 사용 중인지 확인 후, 불필요 시 계정 잠금/삭제 또는 nologin/false 쉘로 변경.")
    else:
        u49.append("    [※] 최종 결과: 점검 필요")
        u49.append("        사유: 로그인 가능한 일반 계정이 존재하므로,")
        u49.append("              각 계정이 실제 사용 중인지(퇴직/전직/휴직 계정 여부 등) 관리자가 추가로 확인해야 함.")
        u49.append("        조치: 사용하지 않는 계정은 계정 잠금(usermod -L) 또는 삭제(userdel) 등으로 처리.")

    save_result("[U-49] 불필요한 계정 제거", "\n".join(u49))

    # 보고서용 구조 추가
    content_str = "\n".join(u49)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u49_report = {
        "code": "U-49",
        "title": "불필요한 계정 제거",
        "check_content": "/etc/passwd의 로그인 가능 계정 확인 및 불필요 계정 식별",
        "purpose": "불필요한 계정으로 인한 권한 오용 및 공격 표면 증가 방지",
        "risk": "불필요한 계정이 활성화되어 있으면 계정 탈취 등 공격에 악용될 수 있음",
        "criteria": "불필요한 계정이 제거되었거나 잠금 처리된 경우 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": '''awk -F: '$3>=1000 && $3!=65534{print $1":"$3}' /etc/passwd''',
        "result": result_status,
        "reasoning": f"판단 근거: /etc/passwd에서 로그인 가능한 계정 및 default 계정 상태 요약: {observed_snippet}",
        "action": "불필요한 계정은 계정 잠금(usermod -L) 또는 삭제(userdel)로 처리"
    }
    add_report(u49_report)

# =========================================================
# U-50 (하) 1.11 관리자 그룹(root 그룹)에 최소한의 계정 포함
# =========================================================
def check_u50_abc():

    print_check_start("U-50", "관리자 그룹(root 그룹)에 최소한의 계정 포함")

    u50 = []
    u50.append(" [U-50] 관리자 그룹(root 그룹)에 최소한의 계정 포함")
    u50.append("")
    u50.append("<점검사항>")
    u50.append("점검내용 : /etc/group에서 root(GID=0) 그룹에 root 외 불필요한 계정이 포함되어 있는지 확인")
    u50.append("점검목적 : 관리자 권한을 가진 계정 수를 최소화하여 권한 남용 위험을 줄임")
    u50.append("보안위협 : 관리자 그룹에 불필요 계정이 포함되면 해당 계정 탈취 시 전체 시스템 장악 가능")
    u50.append("")
    u50.append("<점검 방식>")
    u50.append("판단기준 :")
    u50.append("  - 양호 : root 그룹에는 root만 포함되어 있는 경우")
    u50.append("  - 취약 : root 외의 계정이 포함되어 있는 경우")
    u50.append("")
    u50.append("점검 절차(스크립트 기준) :")
    u50.append("  1) /etc/group 파일에서 GID=0인 항목 및 멤버 목록 확인")
    u50.append("")
    u50.append("<판단근거>")
    u50.append("")

    GROUP_FILE = "/etc/group"

    root_group_members = []
    root_group_found = False

    # ---------------------------------------------------------
    # [1] /etc/group 파일에서 root 그룹 정보 조회
    # ---------------------------------------------------------
    u50.append("[1] root 그룹 구성원 점검")

    if os.path.exists(GROUP_FILE):
        lines = read_file(GROUP_FILE)

        for line in lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 4:
                continue

            group_name = parts[0]
            gid_str = parts[2]
            members = parts[3].split(",") if parts[3] else []

            # root:x:0:root,admin 형식
            if group_name == "root" and gid_str == "0":
                root_group_found = True
                root_group_members = [m.strip() for m in members if m.strip()]

                u50.append(f"    - root 그룹 구성원: {', '.join(root_group_members) if root_group_members else '(root만 존재)'}")
                break

        if not root_group_found:
            u50.append("    - root 그룹(GID=0)을 찾을 수 없음 (비정상 환경)")
    else:
        u50.append("    - /etc/group 파일 없음 (비정상 환경)")

    # ---------------------------------------------------------
    # [2] 최종 판정
    # ---------------------------------------------------------
    u50.append("\n[2] 최종 판정")

    if not root_group_found:
        u50.append("    [!] 최종 결과: 취약 — root 그룹이 존재하지 않음 (시스템 구성 이상).")
    else:
        # root 그룹에 root 외 계정이 포함되어 있으면 취약
        non_root_members = [m for m in root_group_members if m != "root"]

        if not non_root_members:
            u50.append("    [✓] 최종 결과: 양호 — root 그룹에는 root만 포함되어 있음.")
        else:
            u50.append("    [!] 최종 결과: 취약")
            u50.append(f"        사유: root 그룹에 root 외 추가 계정 존재 → {', '.join(non_root_members)}")
            u50.append("        조치: /etc/group 편집 후 불필요 계정 제거")
            u50.append("              예) root:x:0:root,test → test 계정 제거 필요")

    save_result("[U-50] 관리자 그룹 최소 계정 포함 여부", "\n".join(u50))

    # 보고서용 구조 추가
    content_str = "\n".join(u50)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u50_report = {
        "code": "U-50",
        "title": "관리자 그룹(root 그룹)에 최소한의 계정 포함",
        "check_content": "/etc/group에서 root(GID=0) 그룹의 멤버 확인",
        "purpose": "관리자 권한을 가진 계정 수를 최소화하여 권한 남용 위험 감소",
        "risk": "root 그룹에 불필요 계정이 포함되면 탈취 시 전체 시스템 장악 가능",
        "criteria": "root 그룹에 root만 포함되어 있으면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "getent group 0 || grep -E '^root:' /etc/group",
        "result": result_status,
        "reasoning": f"판단 근거: root 그룹 멤버 구성 요약: {observed_snippet}",
        "action": "/etc/group 편집 후 root 그룹에서 불필요 계정 제거"
    }
    add_report(u50_report)


# =========================================================
# U-51 (하) 1.12 계정이 존재하지 않는 GID 금지
# =========================================================
def check_u51_abc():

    print_check_start("U-51", "계정이 존재하지 않는 GID 금지")

    u51 = []
    u51.append(" [U-51] 계정이 존재하지 않는 GID 금지")
    u51.append("")
    u51.append("<점검사항>")
    u51.append("점검내용 : /etc/group의 GID가 /etc/passwd의 계정에 대응되는지 확인")
    u51.append("점검목적 : 존재하지 않는 계정의 GID가 남아있을 경우 권한 관리 혼선을 방지")
    u51.append("보안위협 : 사용되지 않는 GID가 남아있으면 권한 오용의 원인이 될 수 있음")
    u51.append("")
    u51.append("<점검 방식>")
    u51.append("판단기준 :")
    u51.append("  - 양호 : 모든 GID가 적절한 계정에 매핑되는 경우")
    u51.append("  - 취약 : 계정이 존재하지 않는 GID가 그룹에 남아있는 경우")
    u51.append("")
    u51.append("점검 절차(스크립트 기준) :")
    u51.append("  1) /etc/group의 GID와 /etc/passwd의 기본 GID 비교")
    u51.append("")
    u51.append("<판단근거>")
    u51.append("")

    GROUP_FILE = "/etc/group"
    PASSWD_FILE = "/etc/passwd"

    groups = []               # {name, gid, members}
    primary_gids = set()      # /etc/passwd의 기본 GID들
    member_usernames = set()  # /etc/group 멤버 필드에 등장하는 사용자들

    # ---------------------------------------------------------
    # [1] /etc/group 파일에서 그룹 정보 수집
    # ---------------------------------------------------------
    u51.append("[1] /etc/group 그룹 정보 수집")

    if os.path.exists(GROUP_FILE):
        group_lines = read_file(GROUP_FILE)

        for line in group_lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 4:
                continue

            group_name = parts[0]
            gid_str    = parts[2]
            members    = parts[3].split(",") if parts[3] else []

            try:
                gid = int(gid_str)
            except ValueError:
                continue

            members_clean = [m.strip() for m in members if m.strip()]
            for m in members_clean:
                member_usernames.add(m)

            groups.append({
                "name": group_name,
                "gid": gid,
                "members": members_clean
            })

        u51.append(f"    - 그룹 개수: {len(groups)}개")
    else:
        u51.append("    - /etc/group 파일이 존재하지 않음 (비정상 환경)")
        save_result("[U-51] 계정이 존재하지 않는 GID 금지", "\n".join(u51))
        # 여기서 더 진행해도 의미 없으니 반환 느낌으로 종료 (뒤 로직 실행 안 하려면 구조 조정 필요)
        # 현재 양식 유지 차원에서 그냥 결과만 저장하고 넘어감.

    # ---------------------------------------------------------
    # [2] /etc/passwd에서 사용자별 primary GID 수집
    # ---------------------------------------------------------
    u51.append("\n[2] /etc/passwd 사용자별 primary GID 수집")

    if os.path.exists(PASSWD_FILE):
        passwd_lines = read_file(PASSWD_FILE)

        user_count = 0
        for line in passwd_lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 4:
                continue

            username = parts[0]
            gid_str  = parts[3]

            try:
                gid = int(gid_str)
            except ValueError:
                continue

            primary_gids.add(gid)
            user_count += 1

        u51.append(f"    - 사용자 계정 수: {user_count}개")
        u51.append(f"    - primary GID로 사용 중인 GID 개수: {len(primary_gids)}개")
    else:
        u51.append("    - /etc/passwd 파일이 존재하지 않음 (비정상 환경)")

    # ---------------------------------------------------------
    # [3] 계정이 존재하지 않는 GID(고아 그룹) 후보 탐지
    #      - 어떤 계정도 primary GID로 사용하지 않고
    #      - /etc/group 멤버 리스트에도 아무도 없는 그룹
    # ---------------------------------------------------------
    u51.append("\n[3] 계정이 존재하지 않는 GID(고아 그룹) 후보 탐지")

    orphan_groups = []

    for g in groups:
        gid = g["gid"]
        members = g["members"]

        # 조건:
        # 1) primary_gids에 포함되지 않음
        # 2) 멤버 목록이 비어 있음
        # => 시스템/운영에 사용되지 않을 가능성이 높은 그룹
        if gid not in primary_gids and len(members) == 0:
            orphan_groups.append(g)

    if orphan_groups:
        u51.append("    - 다음 그룹들은 어떤 계정도 사용하지 않고, 멤버도 없는 '고아 GID' 후보입니다:")
        for g in orphan_groups:
            u51.append(f"      * 그룹명: {g['name']}, GID: {g['gid']}")
    else:
        u51.append("    - '계정이 존재하지 않는 GID' 후보 그룹은 발견되지 않음.")

    # ---------------------------------------------------------
    # [4] 최종 판정
    # ---------------------------------------------------------
    u51.append("\n[4] 최종 판정")

    if not orphan_groups:
        u51.append("    [✓] 최종 결과: 양호 — 계정이 존재하지 않는 불필요 그룹(GID) 후보가 없음.")
    else:
        u51.append("    [※] 최종 결과: 점검 필요")
        u51.append("        사유: 계정이 사용하지 않는 GID를 가진 그룹이 존재함.")
        u51.append("        조치: 해당 그룹이 실제로 시스템/업무에서 사용되는지 관리자와 협의하여,")
        u51.append("              불필요한 경우 groupdel 명령 등으로 제거 권고.")

    save_result("[U-51] 계정이 존재하지 않는 GID 금지", "\n".join(u51))

    # 보고서용 구조 추가
    content_str = "\n".join(u51)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u51_report = {
        "code": "U-51",
        "title": "계정이 존재하지 않는 GID 금지",
        "check_content": "/etc/group의 GID와 /etc/passwd의 기본 GID 비교",
        "purpose": "존재하지 않는 계정의 GID가 남아있을 경우 권한 관리 혼선 방지",
        "risk": "사용되지 않는 GID가 남아있으면 권한 오용 원인이 될 수 있음",
        "criteria": "모든 GID가 적절한 계정에 매핑되어 있으면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "awk -F: '{print $3}' /etc/group | sort -n | uniq",
        "result": result_status,
        "reasoning": f"판단 근거: 고아 GID 후보 목록 요약: {observed_snippet}",
        "action": "고아 GID가 실제로 사용되지 않으면 groupdel 명령으로 제거 권고"
    }
    add_report(u51_report)


# =========================================================
# U-52 (중) 1.13 동일한 UID 금지
# =========================================================
def check_u52_abc():
    print_check_start("U-52", "동일한 UID 금지")

    u52 = []
    u52.append(" [U-52] 동일한 UID 금지")
    u52.append("※ /etc/passwd에서 동일한 UID를 가진 계정이 존재하는지 점검\n")
    u52.append("")
    u52.append("<점검사항>")
    u52.append("점검내용 : /etc/passwd에서 UID 중복 여부를 확인")
    u52.append("점검목적 : UID 중복으로 인한 권한 충돌 및 식별 문제를 방지")
    u52.append("보안위협 : 동일 UID가 여러 계정에 할당되면 계정 권한 추적 및 책임소재가 불분명해짐")
    u52.append("")
    u52.append("<점검 방식>")
    u52.append("판단기준 :")
    u52.append("  - 양호 : 모든 UID가 고유한 경우")
    u52.append("  - 취약 : 동일한 UID가 존재하는 경우")
    u52.append("")
    u52.append("점검 절차(스크립트 기준) :")
    u52.append("  1) /etc/passwd를 읽어 UID 필드의 중복 여부 확인")
    u52.append("")
    u52.append("<판단근거>")
    u52.append("")

    PASSWD = "/etc/passwd"
    uid_map = {}      # uid → [user1, user2, ...]
    duplicate_uid = {}  # 중복 UID만 저장

    # ---------------------------------------------------------
    # [1] /etc/passwd 읽어서 UID 중복 여부 확인
    # ---------------------------------------------------------
    u52.append("[1] /etc/passwd UID 수집")

    if os.path.exists(PASSWD):
        lines = read_file(PASSWD)

        for line in lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 3:
                continue

            username = parts[0]
            uid_str  = parts[2]

            if not uid_str.isdigit():
                continue

            uid = int(uid_str)

            if uid not in uid_map:
                uid_map[uid] = []
            uid_map[uid].append(username)

        # UID 중복 탐지
        for uid, users in uid_map.items():
            if len(users) > 1:
                duplicate_uid[uid] = users
    else:
        u52.append("    - /etc/passwd 파일 없음 (비정상 환경)")
        save_result("[U-52] 동일한 UID 금지", "\n".join(u52))

    # ---------------------------------------------------------
    # [2] 중복 UID 상세 출력
    # ---------------------------------------------------------
    u52.append("\n[2] UID 중복 상세내역")

    if duplicate_uid:
        for uid, users in duplicate_uid.items():
            u52.append(f"    - UID {uid} → 계정: {', '.join(users)}")
    else:
        u52.append("    - 중복 UID 없음")

    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u52.append("\n[3] 최종 판정")

    if duplicate_uid:
        u52.append("    [!] 최종 결과: 취약 — 동일한 UID를 가진 계정 존재")
        u52.append("        조치: usermod -u <새UID> <계정명> 명령으로 각 UID를 고유하게 변경")
    else:
        u52.append("    [✓] 최종 결과: 양호 — 모든 UID가 고유함")

    save_result("[U-52] 동일한 UID 금지", "\n".join(u52))

    # 보고서용 구조 추가
    content_str = "\n".join(u52)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u52_report = {
        "code": "U-52",
        "title": "동일한 UID 금지",
        "check_content": "/etc/passwd에서 UID 중복 여부 확인",
        "purpose": "UID 중복으로 인한 권한 충돌 및 식별 문제 방지",
        "risk": "동일 UID가 여러 계정에 할당되면 책임소재 및 권한 추적이 불명확",
        "criteria": "모든 UID가 고유하면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": '''awk -F: '{print $3":"$1}' /etc/passwd | sort | uniq -d''',
        "result": result_status,
        "reasoning": f"판단 근거: /etc/passwd에서 UID 중복 여부 요약: {observed_snippet}",
        "action": "usermod -u <새UID> <계정명>으로 UID를 고유하게 변경 권고"
    }
    add_report(u52_report)

# =========================================================
# U-53 (하) 1.14 사용자 shell 점검
# =========================================================
def check_u53_abc():

    print_check_start("U-53", "사용자 shell 점검")

    u53 = []
    u53.append(" [U-53] 사용자 shell 점검")
    u53.append("※ 로그인이 불필요한 시스템 계정에 로그인 쉘이 부여되어 있는지 점검\n")
    u53.append("")
    u53.append("<점검사항>")
    u53.append("점검내용 : 시스템 계정에 대해 로그인 쉘이 부여되어 있는지 확인")
    u53.append("점검목적 : 시스템 계정의 불필요한 로그인 가능성을 차단하여 공격 표면을 줄임")
    u53.append("보안위협 : 시스템 계정에 로그인 쉘이 있으면 악성 행위자가 해당 계정으로 접근할 수 있음")
    u53.append("")
    u53.append("<점검 방식>")
    u53.append("판단기준 :")
    u53.append("  - 양호 : 시스템/비로그인 계정에 로그인 불가 쉘이 설정된 경우")
    u53.append("  - 취약 : 로그인 불필요 계정에 로그인 쉘이 설정된 경우")
    u53.append("")
    u53.append("점검 절차(스크립트 기준) :")
    u53.append("  1) /etc/passwd에서 시스템 계정 및 쉘 정보 수집")
    u53.append("")
    u53.append("<판단근거>")
    u53.append("")

    PASSWD_FILE = "/etc/passwd"

    # 일반적으로 로그인이 불필요한 시스템 계정 목록 (가이드 기준)
    system_accounts = {
        "daemon", "bin", "sys", "adm", "listen",
        "nobody", "nobody4", "noaccess", "diag",
        "operator", "games", "gopher"
    }

    # 로그인 불가 쉘(양호 기준)
    non_login_shells = {
        "/usr/sbin/nologin", "/usr/bin/nologin",
        "/sbin/nologin", "/bin/false",
        "nologin", "false"
    }

    u53.append("[1] /etc/passwd 내 시스템 계정 및 쉘 정보 수집")

    suspicious_accounts = []   # 불필요 계정인데 쉘이 nologin/false가 아닌 경우
    checked_accounts = []      # 점검한 계정 목록 기록용

    if os.path.exists(PASSWD_FILE):
        lines = read_file(PASSWD_FILE)

        for line in lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 7:
                continue

            username = parts[0]
            uid_str  = parts[2]
            home     = parts[5]
            shell    = parts[6]

            # UID 숫자 변환
            try:
                uid = int(uid_str)
            except ValueError:
                continue

            # "일반적으로 로그인이 불필요한 계정" 판정:
            #  - 가이드에 나온 계정명 OR UID<100 OR UID>60000 (시스템 계정 범위 참고)
            is_system_like = (
                username in system_accounts or
                uid < 100 or
                uid > 60000
            )

            if not is_system_like:
                continue

            checked_accounts.append((username, uid, shell, home))

            # 쉘이 로그인 불가 쉘이 아니면 의심 대상
            if shell not in non_login_shells and shell != "":
                suspicious_accounts.append((username, uid, shell, home))

        u53.append(f"    - 점검 대상(시스템/불필요 계정 후보) 수: {len(checked_accounts)}개")
    else:
        u53.append("    - /etc/passwd 파일이 존재하지 않음 (비정상 환경)")
        suspicious_accounts = []

    # ---------------------------------------------------------
    # [2] 로그인 불필요 계정 중 로그인 쉘이 설정된 계정 나열
    # ---------------------------------------------------------
    u53.append("\n[2] 로그인 불필요 계정 중 로그인 쉘이 설정된 계정")

    if not os.path.exists(PASSWD_FILE):
        u53.append("    - 계정 정보를 조회할 수 없어 점검을 수행하지 못함.")
    elif suspicious_accounts:
        u53.append("    - 다음 계정들은 시스템/불필요 계정 후보임에도 로그인 쉘이 설정되어 있습니다:")
        for name, uid, shell, home in suspicious_accounts:
            u53.append(f"      * 계정: {name}, UID: {uid}, SHELL: {shell}, HOME: {home}")
    else:
        u53.append("    - 로그인 불필요 계정 중 로그인 쉘이 설정된 계정은 발견되지 않음.")

    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u53.append("\n[3] 최종 판정")

    if not os.path.exists(PASSWD_FILE):
        u53.append("    [!] 최종 결과: 점검 실패 — /etc/passwd 파일 없음 (시스템 계정 정보 비정상).")
        u53.append("        조치: 시스템 계정 정보 파일 상태를 우선 점검해야 함.")
    else:
        if suspicious_accounts:
            u53.append("    [!] 최종 결과: 취약 — 로그인이 불필요한 계정에 정상 로그인 쉘이 부여되어 있음.")
            u53.append("        조치: 아래 계정들의 쉘을 /sbin/nologin 또는 /bin/false 등 로그인 불가 쉘로 변경 권고.")
            u53.append("              예) usermod -s /sbin/nologin <계정명>")
        else:
            u53.append("    [✓] 최종 결과: 양호 — 로그인이 불필요한 계정에 로그인 쉘이 부여되어 있지 않음.")

    save_result("[U-53] 사용자 shell 점검", "\n".join(u53))

    # 보고서용 구조 추가
    content_str = "\n".join(u53)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u53_report = {
        "code": "U-53",
        "title": "사용자 shell 점검",
        "check_content": "/etc/passwd에서 시스템 계정의 쉘 정보를 확인하여 로그인 불필요 계정의 로그인 쉘 유무 점검",
        "purpose": "시스템 계정의 불필요한 로그인 가능성을 차단하여 공격 표면을 줄임",
        "risk": "시스템 계정에 로그인 쉘이 있으면 악성 행위자가 해당 계정으로 접근 가능",
        "criteria": "시스템/비로그인 계정에 로그인 불가 쉘이 설정되면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": '''awk -F: '$3<100 || $3>60000{print $1":"$7}' /etc/passwd''',
        "result": result_status,
        "reasoning": f"판단 근거: 시스템 계정 및 쉘 정보 요약: {observed_snippet}",
        "action": "로그인 불필요 계정은 /sbin/nologin 또는 /bin/false 등으로 쉘 변경 권고"
    }
    add_report(u53_report)


# =========================================================
# U-54 (하) 1.15 Session Timeout 설정
# =========================================================
def check_u54_abc():

    print_check_start("U-54", "Session Timeout 설정")

    u54 = []
    u54.append(" [U-54] Session Timeout 설정")
    u54.append("※ 사용자 환경설정 파일(/etc/profile, /etc/bashrc 등)에서 Session Timeout(TMODE/TMOUT/autologout) 설정 여부 점검\n")
    u54.append("")
    u54.append("<점검사항>")
    u54.append("점검내용 : 세션 타임아웃(TMO 또는 TMOUT 등) 설정 여부 및 값이 권고 범위 이내인지 확인")
    u54.append("점검목적 : 세션 방치로 인한 권한 도용 및 세션 탈취 위험을 줄임")
    u54.append("보안위협 : 세션 타임아웃 미설정 시 장시간 열린 세션이 악용될 수 있음")
    u54.append("")
    u54.append("<점검 방식>")
    u54.append("판단기준 :")
    u54.append("  - 양호 : TMOUT/autologout 값이 조직 권고(예: 600초) 이하로 설정된 경우")
    u54.append("  - 취약 : 설정값이 없거나 권고값 초과인 경우")
    u54.append("")
    u54.append("점검 절차(스크립트 기준) :")
    u54.append("  1) /etc/profile, /etc/bashrc, /etc/profile.d 등의 파일에서 TMOUT/autologout 값을 검색")
    u54.append("")
    u54.append("<판단근거>")
    u54.append("")

    # 점검 대상 파일들
    CHECK_FILES = [
        "/etc/profile",
        "/etc/bash.bashrc",
        "/etc/bashrc",
        "/etc/profile.d",
        "/etc/csh.login",
        "/etc/csh.cshrc"
    ]

    # 타임아웃 값 기준
    TIMEOUT_LIMIT = 600  # 600초 이하이어야 양호

    found_timeout_values = []   # TMOUT 또는 autologout 값 저장
    files_checked = []          # 점검에 사용된 파일 목록


    def extract_timeout_value(line):
        """TMOUT=600 또는 set autologout=10 같은 형태에서 값을 추출"""
        import re

        # TMOUT=600 패턴
        m = re.search(r'\bTMOUT\s*=\s*(\d+)', line)
        if m:
            return int(m.group(1))

        # csh autologout 패턴 (분 단위)
        m2 = re.search(r'\bautologout\s*=\s*(\d+)', line)
        if m2:
            # autologout=10 → 10분 → 600초로 변환
            return int(m2.group(1)) * 60

        return None


    u54.append("[1] Session Timeout 설정값 검색")

    for path in CHECK_FILES:
        if os.path.isdir(path):
            # /etc/profile.d 내부의 모든 스크립트 파일을 검사
            for fname in os.listdir(path):
                full = os.path.join(path, fname)
                if os.path.isfile(full):
                    files_checked.append(full)
                    lines = read_file(full)
                    for line in lines:
                        val = extract_timeout_value(line)
                        if val is not None:
                            found_timeout_values.append((full, line.strip(), val))
        elif os.path.isfile(path):
            files_checked.append(path)
            lines = read_file(path)
            for line in lines:
                val = extract_timeout_value(line)
                if val is not None:
                    found_timeout_values.append((path, line.strip(), val))

    u54.append(f"    - 점검한 설정 파일 수: {len(files_checked)}개")

    if found_timeout_values:
        u54.append("\n[2] 발견된 Session Timeout 설정값")
        for fpath, raw, val in found_timeout_values:
            status = "양호" if val <= TIMEOUT_LIMIT else "취약"
            u54.append(f"    * 파일: {fpath}")
            u54.append(f"      설정: {raw}  → 해석값: {val}초 → [{status}]")
    else:
        u54.append("\n[2] Session Timeout 설정값을 발견하지 못함.")


    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u54.append("\n[3] 최종 판정")

    if not found_timeout_values:
        u54.append("    [!] 최종 결과: 취약 — TMOUT/autologout 설정이 없음.")
        u54.append("        조치: /etc/profile 또는 /etc/csh.login 등에 아래 설정 추가 필요.")
        u54.append("              TMOUT=600; export TMOUT   또는   set autologout=10")
    else:
        # 하나라도 기준 위반이 있으면 취약
        if any(val > TIMEOUT_LIMIT for (_, _, val) in found_timeout_values):
            u54.append("    [!] 최종 결과: 취약 — 일부 Session Timeout 값이 600초 초과.")
            u54.append("        조치: 관련 파일의 TMOUT/autologout 값을 600초 이하로 수정 필요.")
        else:
            u54.append("    [✓] 최종 결과: 양호 — Session Timeout 값이 600초 이하로 설정되어 있음.")

    save_result("[U-54] Session Timeout 설정", "\n".join(u54))

    # 보고서용 구조 추가
    content_str = "\n".join(u54)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u54_report = {
        "code": "U-54",
        "title": "Session Timeout 설정",
        "check_content": "사용자 환경설정 파일에서 TMOUT/TMOUT 등 세션 타임아웃 설정 검색",
        "purpose": "세션 방치로 인한 권한 도용 및 세션 탈취 위험을 줄임",
        "risk": "세션 타임아웃 미설정 시 장시간 열린 세션이 악용될 수 있음",
        "criteria": "TMOUT/autologout 값이 600초 이하이면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "grep -E '^TMOUT' /etc/profile /etc/bashrc /etc/profile.d/* 2>/dev/null",
        "result": result_status,
        "reasoning": f"판단 근거: 발견된 TMOUT/autologout 값 요약: {observed_snippet}",
        "action": "TMOUT=600; export TMOUT 또는 set autologout=10 추가 권고"
    }
    add_report(u54_report)

# =========================================================
# U-55 (하) 2. 파일 및 디렉터리 관리 > 2.15 hosts.lpd 파일 소유자 및 권한 설정
# =========================================================

def check_u55_abc():
    print_check_start("U-55", "hosts.lpd 파일 소유자 및 권한 설정")

    u55 = []
    u55.append(" [U-55] hosts.lpd 파일 소유자 및 권한 설정")
    u55.append("※ /etc/hosts.lpd 파일 존재 여부 및 소유자/권한 설정 적절성 점검\n")
    u55.append("")
    u55.append("<점검사항>")
    u55.append("점검내용 : /etc/hosts.lpd 파일의 존재 및 소유자/권한이 권고 수준인지 확인")
    u55.append("점검목적 : hosts.lpd 등 레거시 파일로 인한 보안 취약점 차단")
    u55.append("보안위협 : 파일 존재 및 권한이 부적절하면 정보 노출 또는 오용될 수 있음")
    u55.append("")
    u55.append("<점검 방식>")
    u55.append("판단기준 :")
    u55.append("  - 양호 : 파일이 없거나 소유자 root, 권한이 600 등 최소 권한일 경우")
    u55.append("  - 취약 : 파일이 존재하고 권한/소유자가 권고와 다를 경우")
    u55.append("")
    u55.append("점검 절차(스크립트 기준) :")
    u55.append("  1) /etc/hosts.lpd 존재 여부 확인 및 os.stat로 소유자/권한 확인")
    u55.append("")
    u55.append("<판단근거>")
    u55.append("")

    HOSTS_LPD = "/etc/hosts.lpd"

    # ---------------------------------------------------------
    # [1] 파일 존재 여부 점검
    # ---------------------------------------------------------
    u55.append("[1] hosts.lpd 파일 존재 여부 점검")

    if not os.path.exists(HOSTS_LPD):
        u55.append("    - /etc/hosts.lpd 파일이 존재하지 않음 → 양호 (사용하지 않는 것이 권장됨)")
        file_exists = False
    else:
        u55.append("    - /etc/hosts.lpd 파일이 존재함")
        file_exists = True

    # ---------------------------------------------------------
    # [2] 파일 권한 및 소유자 점검
    # ---------------------------------------------------------
    u55.append("\n[2] 파일 소유자 및 권한 점검")

    owner_ok = False
    perm_ok = False

    if file_exists:
        try:
            st = os.stat(HOSTS_LPD)

            uid = st.st_uid
            mode = st.st_mode & 0o777  # 권한 숫자만 추출
            perm_str = stat.filemode(st.st_mode)

            try:
                owner = pwd.getpwuid(uid).pw_name
            except KeyError:
                owner = f"UID({uid})"

            u55.append(f"    - 파일 소유자: {owner}")
            u55.append(f"    - 파일 권한: {perm_str} ({mode:04o})")

            # 조건: root 소유, 권한 600
            owner_ok = (owner == "root")
            perm_ok = (mode == 0o600)

            if owner_ok:
                u55.append("    - 소유자 기준 충족 (root)")
            else:
                u55.append("    - 소유자 기준 불충족 (root 아님)")

            if perm_ok:
                u55.append("    - 권한 기준 충족 (600)")
            else:
                u55.append("    - 권한 기준 불충족 (600이 아님)")

        except Exception as e:
            u55.append(f"    - 파일 조회 중 오류 발생: {e}")
            owner_ok = False
            perm_ok = False
    else:
        u55.append("    - 파일이 없으므로 권한 및 소유자 점검 불필요")

    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u55.append("\n[3] 최종 판정")

    if not file_exists:
        u55.append("    [✓] 최종 결과: 양호 — hosts.lpd 파일이 삭제되어 있음(권장).")
        u55.append("        조치: 없음")
    else:
        # 파일이 존재할 경우 조건 검사
        if owner_ok and perm_ok:
            u55.append("    [✓] 최종 결과: 양호 — 소유자 및 권한 설정이 적절함.")
        else:
            u55.append("    [!] 최종 결과: 취약 — hosts.lpd 파일 설정이 기준을 충족하지 않음.")
            u55.append("        조치:")
            u55.append("            1) 가능하면 /etc/hosts.lpd 파일 삭제 권장: rm -f /etc/hosts.lpd")
            u55.append("            2) 파일을 사용해야 할 경우:")
            u55.append("               chmod 600 /etc/hosts.lpd")
            u55.append("               chown root /etc/hosts.lpd")

    save_result("[U-55] hosts.lpd 파일 소유자 및 권한 설정", "\n".join(u55))

    # 보고서용 구조 추가
    content_str = "\n".join(u55)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u55_report = {
        "code": "U-55",
        "title": "hosts.lpd 파일 소유자 및 권한 설정",
        "check_content": "/etc/hosts.lpd 파일의 존재 및 소유자/권한 확인",
        "purpose": "레거시 파일(hosts.lpd)로 인한 보안 취약점 차단",
        "risk": "파일 존재 및 권한이 부적절하면 정보 노출 또는 오용될 수 있음",
        "criteria": "파일이 없거나 소유자 root, 권한 600이면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "ls -l /etc/hosts.lpd 2>/dev/null || echo 'absent'",
        "result": result_status,
        "reasoning": f"판단 근거: hosts.lpd 파일 존재 및 권한 정보 요약: {observed_snippet}",
        "action": "파일이 필요 없으면 삭제, 필요 시 chmod 600 및 chown root 설정 권고"
    }
    add_report(u55_report)


# =========================================================
# U-56 (중) 2.17 UMASK 설정 관리  (실제 umask 명령어 기반 점검 버전)
# =========================================================
def check_u56_abc():

    print_check_start("U-56", "UMASK 설정 관리")

    u56 = []
    u56.append(" [U-56] UMASK 설정 관리")
    u56.append("※ 실제 셸 환경에서 umask 명령어 출력값을 기준으로, UMASK 값이 022 이상인지 점검\n")
    u56.append("")
    u56.append("<점검사항>")
    u56.append("점검내용 : 현재 셸 환경의 umask 값을 확인하여 최소 권한 설정(예: 022) 준수 여부 확인")
    u56.append("점검목적 : 신규 파일/디렉터리에 과도한 권한이 부여되는 것을 방지")
    u56.append("보안위협 : 낮은 umask 값으로 인해 파일/디렉터리가 과도하게 공개될 수 있음")
    u56.append("")
    u56.append("<점검 방식>")
    u56.append("판단기준 :")
    u56.append("  - 양호 : umask 값이 022 이상으로 설정된 경우")
    u56.append("  - 취약 : umask 값이 022 미만인 경우")
    u56.append("")
    u56.append("점검 절차(스크립트 기준) :")
    u56.append("  1) 비대화형 셸에서 umask 명령을 실행하여 현재 값을 확인")
    u56.append("")
    u56.append("<판단근거>")
    u56.append("")

    import subprocess

    # ---------------------------------------------------------
    # [1] 현재 UMASK 값 조회
    # ---------------------------------------------------------
    u56.append("[1] 현재 UMASK 값 조회")

    umask_raw = None
    umask_oct_str = None
    umask_val = None
    error_msg = None

    try:
        # 비대화형 셸(sh)에서 기본 umask 값을 가져옴
        umask_raw = subprocess.check_output(
            ["sh", "-c", "umask"],
            text=True
        ).strip()

        u56.append(f"    - umask 명령어 출력값(raw): {umask_raw}")

        # 숫자만 남기기 (예: "0022", "022", "22" 등)
        # 보통 3~4자리 옥탈 문자열이므로, 뒤에서 최대 4자리만 취함
        import re
        m = re.search(r'(\d{3,4})$', umask_raw)
        if m:
            umask_oct_str = m.group(1)
        else:
            umask_oct_str = umask_raw  # 혹시 모를 변형 대비

        # 옥탈 문자열을 정수로 변환
        # 예: "022" -> 0o22, "0027" -> 0o27
        umask_val = int(umask_oct_str, 8)

        u56.append(f"    - 해석된 UMASK(8진수 문자열): {umask_oct_str}")
        u56.append(f"    - 해석된 UMASK(10진수 값): {umask_val}")

    except Exception as e:
        error_msg = str(e)
        u56.append(f"    - umask 명령 실행 중 오류 발생: {error_msg}")

    # ---------------------------------------------------------
    # [2] UMASK 값 기준 분석
    # ---------------------------------------------------------
    u56.append("\n[2] UMASK 값 기준 분석 (022 이상 여부)")

    # 기준: UMASK 값이 022(0o22) 이상이면 양호, 미만이면 취약
    #  - 000, 002, 007 등 → 0o22 미만 → 과도한 권한 → 취약
    #  - 022, 027, 077 등 → 0o22 이상 → 더 restrictive → 양호

    if umask_val is not None:
        LIMIT = 0o22

        if umask_val < LIMIT:
            u56.append(f"    - 현재 UMASK({umask_oct_str}) < 022 → 과도한 권한 부여 가능성 → 취약 기준에 해당.")
            mask_status = "취약"
        else:
            u56.append(f"    - 현재 UMASK({umask_oct_str}) ≥ 022 → 신규 파일/디렉터리에 과도한 권한 부여 위험이 상대적으로 낮음.")
            mask_status = "양호"
    else:
        u56.append("    - UMASK 값을 해석할 수 없어 판단 불가.")
        mask_status = "점검 실패"

    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u56.append("\n[3] 최종 판정")

    if mask_status == "양호":
        u56.append("    [✓] 최종 결과: 양호 — 현재 셸 환경의 UMASK 값이 022 이상으로 설정되어 있음.")
        u56.append("        (신규 파일/디렉터리에 과도한 퍼미션이 부여될 가능성이 낮음)")
    elif mask_status == "취약":
        u56.append("    [!] 최종 결과: 취약 — 현재 셸 환경의 UMASK 값이 022 미만으로 설정되어 있음.")
        u56.append("        조치:")
        u56.append("          1) /etc/profile 또는 /etc/bash.bashrc 등 Start Profile 파일에 아래 설정 추가/수정:")
        u56.append("             umask 022")
        u56.append("          2) 서비스/애플리케이션 계정별 셸 초기화 스크립트(.profile, .bashrc 등)도 동일하게 설정.")
    else:
        u56.append("    [!] 최종 결과: 점검 실패 — umask 값을 확인하지 못해 상태를 판정할 수 없음.")
        if error_msg:
            u56.append(f"        (오류: {error_msg})")

    save_result("[U-56] UMASK 설정 관리", "\n".join(u56))

    # 보고서용 구조 추가
    content_str = "\n".join(u56)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u56_report = {
        "code": "U-56",
        "title": "UMASK 설정 관리",
        "check_content": "현재 셸 환경의 umask 값을 확인하여 022 이상인지 점검",
        "purpose": "신규 파일/디렉터리에 과도한 권한 부여 방지",
        "risk": "낮은 umask 값으로 인해 파일/디렉터리가 과도하게 공개될 수 있음",
        "criteria": "umask 값이 022 이상이면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": "umask",
        "result": result_status,
        "reasoning": f"판단 근거: umask 명령 출력 및 해석 결과 요약: {observed_snippet}",
        "action": "/etc/profile 등에 umask 022 설정 권고"
    }
    add_report(u56_report)


# =========================================================
# U-57 (중) 2.18 홈디렉토리 소유자 및 권한 설정
# =========================================================
def check_u57_abc():

    print_check_start("U-57", "홈디렉토리 소유자 및 권한 설정")

    u57 = []
    u57.append(" [U-57] 홈디렉토리 소유자 및 권한 설정")
    u57.append("※ /etc/passwd 기준 사용자 홈 디렉터리의 소유자 및 타 사용자 쓰기 권한 설정 점검\n")
    u57.append("")
    u57.append("<점검사항>")
    u57.append("점검내용 : 사용자 홈디렉터리의 소유자와 권한(특히 타 사용자 쓰기 권한)이 적절한지 확인")
    u57.append("점검목적 : 홈디렉터리 내 민감파일의 무단 접근 및 수정 방지")
    u57.append("보안위협 : 홈디렉토리 권한이 느슨하면 다른 사용자가 파일을 읽거나 변경할 수 있음")
    u57.append("")
    u57.append("<점검 방식>")
    u57.append("판단기준 :")
    u57.append("  - 양호 : 홈디렉토리 소유자가 해당 사용자이며 그룹/타 사용자 쓰기 권한이 없거나 제한된 경우")
    u57.append("  - 취약 : 홈디렉토리에 타 사용자(그룹/others) 쓰기 권한이 있는 경우")
    u57.append("")
    u57.append("점검 절차(스크립트 기준) :")
    u57.append("  1) /etc/passwd에서 홈디렉토리 목록을 수집하고 os.stat로 소유자/권한 확인")
    u57.append("")
    u57.append("<판단근거>")
    u57.append("")

    PASSWD_FILE = "/etc/passwd"

    checked_homes = []         # (username, uid, home, owner, mode)
    problem_homes = []         # (username, uid, home, owner, mode, issue)
    missing_homes = []         # (username, uid, home)
    parse_error = False

    u57.append("[1] /etc/passwd에서 사용자 홈 디렉터리 정보 수집")

    if os.path.exists(PASSWD_FILE):
        lines = read_file(PASSWD_FILE)
        for line in lines:
            line = line.strip()
            if not line or line.startswith("#"):
                continue

            parts = line.split(":")
            if len(parts) < 7:
                continue

            username = parts[0]
            uid_str  = parts[2]
            home     = parts[5]
            shell    = parts[6]

            # UID 숫자 변환
            try:
                uid = int(uid_str)
            except ValueError:
                continue

            # 일반 사용자(로그인 계정)만 대상: 우분투 기준 보통 UID 1000 이상
            if uid < 1000:
                continue

            # 홈 디렉터리 유효성 체크
            if not home or home in ["/", "/nonexistent", "/dev/null"]:
                missing_homes.append((username, uid, home))
                continue

            if not os.path.isdir(home):
                missing_homes.append((username, uid, home))
                continue

            # 실제 디렉터리 정보 조회
            try:
                st = os.stat(home)
                owner_uid = st.st_uid
                mode = st.st_mode & 0o777
                try:
                    owner_name = pwd.getpwuid(owner_uid).pw_name
                except KeyError:
                    owner_name = f"UID({owner_uid})"

                checked_homes.append((username, uid, home, owner_name, mode))

                owner_ok = (owner_name == username)
                others_w = bool(mode & 0o002)  # other 쓰기 비트

                issues = []
                if not owner_ok:
                    issues.append("소유자가 해당 계정이 아님")
                if others_w:
                    issues.append("other(타 사용자) 쓰기 권한(o+w) 허용됨")

                if issues:
                    problem_homes.append(
                        (username, uid, home, owner_name, mode, ", ".join(issues))
                    )
            except Exception as e:
                parse_error = True
                problem_homes.append(
                    (username, uid, home, "알 수 없음", 0o000, f"상태 확인 오류: {e}")
                )
    else:
        u57.append("    - /etc/passwd 파일이 존재하지 않음 (비정상 환경)")
        parse_error = True

    u57.append(f"    - 점검 대상 사용자 수(UID ≥ 1000): {len(checked_homes)}명")
    u57.append(f"    - 홈 디렉터리가 존재하지 않거나 유효하지 않은 사용자 수: {len(missing_homes)}명")

    # ---------------------------------------------------------
    # [2] 문제 있는 홈 디렉터리 상세
    # ---------------------------------------------------------
    u57.append("\n[2] 문제(Home 권한/소유자) 가능성이 있는 홈 디렉터리 목록")

    if missing_homes:
        u57.append("    - 홈 디렉터리가 없거나 유효하지 않은 사용자:")
        for username, uid, home in missing_homes:
            u57.append(f"      * 계정: {username} (UID: {uid}), 홈디렉터리: {home or '(미설정)'}")

    if problem_homes:
        u57.append("    - 소유자 또는 권한 설정에 문제가 있는 홈 디렉터리:")
        for username, uid, home, owner_name, mode, issue in problem_homes:
            try:
                # stat.filemode를 사용하되, S_IFDIR이 없으면 대체 방식 사용
                if hasattr(stat, 'S_IFDIR'):
                    perm_str = stat.filemode(mode | stat.S_IFDIR)
                else:
                    # Windows 또는 stat.S_IFDIR이 없는 경우
                    perm_str = f"d{oct(mode)[2:].zfill(3)}"
            except Exception:
                perm_str = f"d{oct(mode)[2:].zfill(3)}"
            u57.append(f"      * 계정: {username} (UID: {uid})")
            u57.append(f"        홈디렉터리: {home}")
            u57.append(f"        실제 소유자: {owner_name}")
            u57.append(f"        권한: {perm_str} ({mode:04o})")
            u57.append(f"        문제: {issue}")
    else:
        if not missing_homes and not parse_error:
            u57.append("    - 홈 디렉터리 소유자 및 권한 설정에 문제 의심 항목 없음.")
        elif not problem_homes:
            u57.append("    - 권한/소유자 상의 명확한 문제 계정은 발견되지 않음.")


    # ---------------------------------------------------------
    # [3] 최종 판정
    # ---------------------------------------------------------
    u57.append("\n[3] 최종 판정")

    if parse_error and not checked_homes:
        u57.append("    [!] 최종 결과: 점검 실패 — /etc/passwd 또는 홈디렉터리 상태를 정상적으로 조회하지 못함.")
    elif problem_homes or missing_homes:
        u57.append("    [!] 최종 결과: 취약 — 일부 계정의 홈 디렉터리가 부적절한 소유자 또는 권한을 가짐.")
        u57.append("        조치:")
        u57.append("          1) 홈 디렉터리 소유자가 계정 본인인지 확인 후, 아래 예시처럼 수정:")
        u57.append("             chown <user_name>:<user_group> <user_home_directory>")
        u57.append("          2) 타 사용자(other)의 쓰기 권한 제거:")
        u57.append("             chmod o-w <user_home_directory>")
        u57.append("          3) 홈 디렉터리가 존재하지 않는 계정은 실제 사용 여부 확인 후,")
        u57.append("             필요 시 올바른 홈 디렉터리 생성 및 소유자/권한 설정.")
    else:
        u57.append("    [✓] 최종 결과: 양호 — 일반 사용자 홈 디렉터리의 소유자 및 권한이 적절하게 설정되어 있음.")
        u57.append("        (소유자는 해당 계정이며, 타 사용자 쓰기 권한(o+w)이 제거된 상태)")

    save_result("[U-57] 홈디렉토리 소유자 및 권한 설정", "\n".join(u57))

    # 보고서용 구조 추가
    content_str = "\n".join(u57)
    result_status = "점검필요"
    if "양호" in content_str:
        result_status = "양호"
    if "취약" in content_str:
        result_status = "취약"
    observed = content_str.strip()
    observed_snippet = observed[:800] + ("..." if len(observed) > 800 else "")

    u57_report = {
        "code": "U-57",
        "title": "홈디렉토리 소유자 및 권한 설정",
        "check_content": "/etc/passwd 기준 사용자 홈 디렉터리의 소유자 및 타 사용자 쓰기 권한 확인",
        "purpose": "홈디렉토리 내 민감파일의 무단 접근 및 수정 방지",
        "risk": "홈디렉토리 권한이 느슨하면 다른 사용자가 파일을 읽거나 변경할 수 있음",
        "criteria": "소유자가 해당 계정이며 타 사용자 쓰기 권한이 없으면 양호",
        "current_status": observed_snippet,
        "current_status_full": observed,
        "observed_output": observed_snippet,
        "command": '''ls -ld /home/* 2>/dev/null | awk '{print $3":"$1":"$9}' ''',
        "result": result_status,
        "reasoning": f"판단 근거: 홈디렉토리 소유자/권한 검사 결과 요약: {observed_snippet}",
        "action": "chown <user>:<group> <home> 및 chmod o-w <home> 등으로 권한/소유자 수정 권고"
    }
    add_report(u57_report)

# =========================================================
# U-58 ~ U62 점검 함수
# =========================================================


# **************************
# U-58 : 홈 디렉토리 존재 관리
# **************************
def check_u58():
    title = "[U-58] 홈 디렉토리 존재 관리"
    content = []
    print("  → [U-58] 홈 디렉토리 존재 관리 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 일반 사용자 계정의 홈 디렉토리가 올바르게 설정 및 존재하는지 점검")
    content.append("점검목적 : 잘못된 홈 디렉토리 설정으로 인한 계정 정보 노출 및 비정상 접근 가능성을 방지하기 위함")
    content.append("보안위협 :")
    content.append("  - 홈 디렉토리가 '/'이거나 존재하지 않는 경우,")
    content.append("    권한 설정이 부적절할 때 시스템 중요 경로 접근 또는 정보 노출 위험이 존재함")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 일반 사용자 계정의 홈 디렉토리가 정상적으로 존재하고, 비정상적인 경로('/')가 아님")
    content.append("  - 취약 : 홈 디렉토리가 비어 있거나 '/', 혹은 실제 디렉토리가 존재하지 않는 일반 사용자 계정이 존재하는 경우")
    content.append("")
    content.append("1) /etc/passwd 파일 존재 여부 확인")
    content.append("2) 시스템 계정을 제외한 일반 사용자(U ID ≥ 1000)에 대해 홈 디렉토리 설정 상태 점검")
    content.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content.append("<판단근거>")

    passwd_path = "/etc/passwd"
    allowed_nohome_users = {
        "root", "daemon", "bin", "sys", "sync", "games", "man", "lp",
        "mail", "news", "uucp", "proxy", "www-data", "backup",
        "list", "irc", "gnats", "nobody", "systemd-network",
        "systemd-resolve", "systemd-timesync", "messagebus",
        "sshd", "postfix", "statd"
    }

    # 1) /etc/passwd 존재 확인
    content.append("1) /etc/passwd 파일 존재 여부 확인")
    if not os.path.exists(passwd_path):
        content.append(f"  - {passwd_path} 파일이 존재하지 않음.")
        content.append("")
        content.append("  [판단]")
        content.append("  - 계정 정보 기본 파일(/etc/passwd)을 찾을 수 없어 홈 디렉토리 설정을 확인할 수 없음.")
        content.append("  - 계정 관리 상태를 확인할 수 없으므로, 보수적으로 '취약(수동 점검 필요)'으로 판단함.")
        overall_status = "취약"
        content.append("")
        content.append(f"[최종 판단] {overall_status} (수동 점검 필요)")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    # 2) /etc/passwd 내용 파싱
    content.append("2) 일반 사용자 계정(UID ≥ 1000)의 홈 디렉토리 설정 확인")
    try:
        raw_lines = read_file(passwd_path)
    except Exception as e:
        content.append(f"  - {passwd_path} 파일 읽기 중 예외 발생: {e}")
        content.append("")
        content.append("  [판단]")
        content.append("  - /etc/passwd 파일을 읽는 과정에서 오류가 발생하여 계정 정보를 확인할 수 없음.")
        content.append("  - 계정 설정 상태를 확인할 수 없으므로 보수적으로 '취약(수동 점검 필요)'으로 판단함.")
        overall_status = "취약"
        content.append("")
        content.append(f"[최종 판단] {overall_status} (수동 점검 필요)")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    lines = [line.rstrip() for line in raw_lines if line.strip() and not line.startswith('#')]

    issues = []
    normal_accounts = []

    for line in lines:
        parts = line.split(":")
        if len(parts) < 7:
            continue

        user = parts[0]
        uid = parts[2]
        home = parts[5]

        try:
            uid_val = int(uid)
        except ValueError:
            uid_val = -1

        # 시스템 계정 제외
        if user in allowed_nohome_users or (0 <= uid_val < 1000):
            continue

        # 일반 사용자 계정 점검
        if not home.strip():
            issues.append(f"  - 계정 {user} (UID={uid}) : 홈 디렉토리 항목이 비어 있음")
            continue

        if home == "/":
            issues.append(f"  - 계정 {user} (UID={uid}) : 홈 디렉토리가 '/'로 설정되어 있음")
            continue

        if not os.path.exists(home):
            issues.append(f"  - 계정 {user} (UID={uid}) : 홈 디렉토리 경로 '{home}'가 실제로 존재하지 않음")
            continue

        normal_accounts.append(f"  - 계정 {user} (UID={uid}) : 홈 디렉토리 정상 ({home})")

    if normal_accounts:
        content.append("  - 홈 디렉토리가 정상인 일반 사용자 계정 예시:")
        # 너무 길어지는 것 방지: 앞에서 몇 개만 출력
        for line in normal_accounts[:10]:
            content.append(line)
        if len(normal_accounts) > 10:
            content.append(f"    ... (총 {len(normal_accounts)}개 계정 중 일부만 표시)")
    else:
        content.append("  - 홈 디렉토리가 정상적으로 확인된 일반 사용자 계정이 없음(또는 일반 사용자 계정 부재)")

    content.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    content.append("[판단]")

    if issues:
        content.append("  - 다음과 같이 홈 디렉토리 설정이 비정상인 일반 사용자 계정이 발견되었음:")
        content.extend(issues)
        content.append("")
        content.append("  - 홈 디렉토리가 비어 있거나 '/', 혹은 실제로 존재하지 않는 경로로 설정된 계정은")
        content.append("    시스템 구조 노출 및 비정상 접근의 위험을 증가시킬 수 있음.")
        overall_status = "취약"
    else:
        content.append("  - 일반 사용자 계정의 홈 디렉토리가 모두 정상적으로 설정되어 있으며,")
        content.append("    비정상 경로('/') 또는 미존재 경로로 설정된 계정이 발견되지 않음.")
        overall_status = "양호"

    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)


# **************************
# U-59 : 숨겨진 파일 및 디렉토리 검색
# **************************
def check_u59():
    title = "[U-59] 숨겨진 파일 및 디렉토리 검색"
    content = []
    print("  → [U-59] 숨겨진 파일 및 디렉토리 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 시스템 내 숨겨진 파일 및 디렉토리(.파일/디렉토리)의 존재 여부 및 적정성 점검")
    content.append("점검목적 : 악성코드, 백도어, 비인가 설정 파일 등이 숨김 속성을 이용해 은닉되는 것을 탐지하기 위함")
    content.append("보안위협 :")
    content.append("  - /etc 등 주요 설정 디렉토리에 숨김 파일이 존재하는 경우,")
    content.append("    악성 스크립트 또는 비인가 설정 파일이 숨어 있을 가능성이 있음")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : /etc, /home 등 주요 디렉토리에 비정상적이거나 불필요한 숨김 파일/디렉토리가 존재하지 않음")
    content.append("  - 취약 : /etc, /home 등에 의심스러운 숨김 파일/디렉토리가 존재하거나,")
    content.append("           경로 자체가 비정상적으로 존재하지 않는 경우")
    content.append("")
    content.append("1) 전체 파일 시스템(/)을 대상으로 숨김 파일/디렉토리 존재 여부 개략 확인")
    content.append("2) /etc, /home 디렉토리 내 숨김 파일 및 디렉토리를 중점 점검")
    content.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content.append("<판단근거>")

    issues = []
    checked_dirs = ["/etc", "/home"]

    all_hidden_files = []
    all_hidden_dirs = []

    content.append("1) 전체 파일 시스템에서 숨김 파일/디렉토리 스캔 (요약)")

    # 전체 스캔 (요약용, 너무 길면 리스트 자체는 보고서에 생략 가능)
    for root, dirs, files in os.walk("/"):
        for d in dirs:
            if d.startswith(".") and d not in [".", ".."]:
                all_hidden_dirs.append(os.path.join(root, d))
        for f in files:
            if f.startswith("."):
                all_hidden_files.append(os.path.join(root, f))

    content.append(f"  - 전체 숨김 디렉토리 개수: {len(all_hidden_dirs)}개")
    content.append(f"  - 전체 숨김 파일 개수: {len(all_hidden_files)}개")
    content.append("  (※ 자세한 전체 목록은 별도 수동 점검 시 활용 권고)")
    content.append("")

    content.append("2) 주요 디렉토리(/etc, /home) 내 숨김 파일/디렉토리 상세 점검")

    for target in checked_dirs:
        content.append(f"  - 점검 대상 디렉토리: {target}")

        if not os.path.exists(target):
            content.append(f"    · [!] {target} 경로가 존재하지 않음")
            issues.append(f"- {target} 경로 없음 → 비정상적인 시스템 상태 가능성")
            continue

        for root, dirs, files in os.walk(target):
            for d in dirs:
                if d.startswith(".") and d not in [".", ".."]:
                    path = os.path.join(root, d)
                    # /etc 내 숨김 디렉토리: 대부분 의심 대상으로 본다(.ssh 등 일부 예외는 허용 가능)
                    if target == "/etc" and os.path.basename(path) not in [".ssh"]:
                        issues.append(f"- /etc 내 숨김 디렉토리 발견: {path}")
            for f in files:
                if f.startswith("."):
                    path = os.path.join(root, f)
                    if target == "/etc":
                        issues.append(f"- /etc 내 숨김 파일 발견: {path}")
                    if target == "/home":
                        issues.append(f"- /home 내 숨김 파일: {path} (사용자 설정 파일일 수 있으므로 추가 검토 필요)")

    content.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    content.append("[판단]")

    if issues:
        content.append("  - 다음과 같이 불필요하거나 의심스러운 숨김 파일/디렉토리가 발견되었음:")
        content.extend(issues)
        content.append("")
        content.append("  - 특히 /etc 내 숨김 파일/디렉토리는 악성 스크립트, 비인가 설정 등이 존재할 가능성이 있어,")
        content.append("    상세한 수동 점검 및 필요 시 삭제/격리 조치가 필요함.")
        overall_status = "취약"
    else:
        content.append("  - /etc, /home 등 주요 디렉토리에서 비정상적이거나 의심스러운 숨김 파일/디렉토리가 발견되지 않음.")
        content.append("  - 일반적인 사용자 환경에서 생성되는 숨김 파일 수준으로 판단됨.")
        overall_status = "양호"

    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)


# **************************
# U-60 : SSH 원격접속 허용
# **************************
def check_u60():
    title = "[U-60] SSH 원격접속 허용"
    content = []
    print("  → [U-60] SSH 원격접속 및 Telnet/FTP 사용 여부 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 원격 접속 시 Telnet/FTP 대신 SSH를 사용하고 있는지 점검")
    content.append("점검목적 : 평문 전송(Telnet/FTP)에 의한 계정 정보 유출을 방지하고, 암호화된 SSH를 사용하도록 하기 위함")
    content.append("보안위협 :")
    content.append("  - Telnet/FTP는 계정/비밀번호를 평문으로 전송하므로, 네트워크 스니핑 등에 의해")
    content.append("    인증 정보가 쉽게 탈취될 수 있음.")
    content.append("  - SSH 비사용 및 Telnet/FTP 사용 시, 원격 접속 보안 수준이 매우 낮아짐.")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : 원격 접속 시 SSH만 사용하며 Telnet/FTP 서비스는 설치 또는 실행되지 않음")
    content.append("  - 취약 : Telnet/FTP 서비스가 설치 또는 실행 중이거나, SSH 서비스가 비활성화된 경우")
    content.append("")
    content.append("1) SSH 서비스 활성 여부 확인 (systemctl is-active ssh)")
    content.append("2) SSH 기본 포트(22/tcp) 리스닝 여부 확인 (ss -tln | grep ':22 ')")
    content.append("3) Telnet 서비스 설치/실행 여부 확인 (dpkg -l, ps -ef)")
    content.append("4) FTP 서비스 설치/실행 여부 확인 (vsftpd, proftpd, pure-ftpd 등)")
    content.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content.append("<판단근거>")

    issues = []

    # 1) SSH 서비스 활성 상태 확인
    content.append("1) SSH 서비스 활성 여부 확인")
    ssh_active = False
    try:
        ssh_status = os.popen("systemctl is-active ssh").read().strip()
        content.append(f"  - systemctl is-active ssh → '{ssh_status}'")
        if ssh_status == "active":
            ssh_active = True
        else:
            issues.append("- SSH 서비스가 'active' 상태가 아님")
    except Exception as e:
        content.append(f"  - SSH 서비스 상태 확인 중 예외 발생: {e}")
        issues.append("- SSH 서비스 상태 확인 실패 (수동 점검 필요)")

    content.append("")

    # 2) SSH 포트 리스닝 확인
    content.append("2) 22/tcp 포트 리스닝 여부 확인")
    try:
        listen_output = os.popen("ss -tln | grep ':22 '").read().strip()
        if listen_output:
            content.append("  - 22/tcp 포트 리스닝 중 (SSH 포트 열림)")
        else:
            content.append("  - 22/tcp 포트 리스닝 없음")
            issues.append("- SSH 기본 포트(22/tcp)가 리스닝 상태가 아님")
    except Exception as e:
        content.append(f"  - 22번 포트 확인 중 예외 발생: {e}")
        issues.append("- 22번 포트 리스닝 상태 확인 실패 (수동 점검 필요)")

    content.append("")

    # 3) Telnet 상태 확인
    content.append("3) Telnet 서비스 설치/실행 여부 확인")
    try:
        telnet_pkg = os.popen("dpkg -l | grep telnetd").read().strip()
        telnet_proc = os.popen("ps -ef | grep telnetd | grep -v grep").read().strip()
        if telnet_pkg or telnet_proc:
            content.append("  - Telnet 관련 패키지 또는 데몬 실행 흔적 발견")
            if telnet_pkg:
                content.append("    · 설치 패키지: telnetd")
            if telnet_proc:
                content.append(f"    · 실행 프로세스: {telnet_proc}")
            issues.append("- Telnet 서비스 설치 또는 실행 중")
        else:
            content.append("  - Telnet 서비스 미사용 (패키지/프로세스 없음)")
    except Exception as e:
        content.append(f"  - Telnet 상태 확인 중 예외 발생: {e}")
        issues.append("- Telnet 상태 확인 실패 (수동 점검 필요)")

    content.append("")

    # 4) FTP 상태 확인
    content.append("4) FTP 서비스 설치/실행 여부 확인 (vsftpd, proftpd, pure-ftpd)")
    try:
        ftp_pkg = os.popen("dpkg -l | grep -E 'vsftpd|proftpd|pure-ftpd'").read().strip()
        ftp_proc = os.popen("ps -ef | grep -E 'vsftpd|proftpd|pure-ftpd' | grep -v grep").read().strip()
        if ftp_pkg or ftp_proc:
            content.append("  - FTP 관련 패키지 또는 데몬 실행 흔적 발견")
            if ftp_pkg:
                content.append("    · 설치 패키지 목록:")
                for line in ftp_pkg.splitlines():
                    content.append(f"      {line}")
            if ftp_proc:
                content.append("    · 실행 프로세스:")
                for line in ftp_proc.splitlines():
                    content.append(f"      {line}")
            issues.append("- FTP 서비스(vsftpd/proftpd/pure-ftpd 등) 설치 또는 실행 중")
        else:
            content.append("  - FTP 서비스 미사용 (패키지/프로세스 없음)")
    except Exception as e:
        content.append(f"  - FTP 상태 확인 중 예외 발생: {e}")
        issues.append("- FTP 상태 확인 실패 (수동 점검 필요)")

    content.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    content.append("[판단]")

    if not issues:
        content.append("  - 원격 접속 서비스로 SSH가 활성화되어 있고, Telnet/FTP 서비스는 사용하지 않는 것으로 확인됨.")
        content.append("  - 원격 접속 시 암호화된 SSH 프로토콜만을 사용하고 있어, 계정 정보 유출 위험이 낮은 상태임.")
        overall_status = "양호"
    else:
        content.append("  - 다음과 같은 문제(또는 불확실한 요소)가 확인되었음:")
        content.extend([f"  {i}" for i in issues])
        content.append("")
        content.append("  - SSH 비활성, 22/tcp 미리스닝, Telnet/FTP 설치 또는 실행 등은")
        content.append("    원격 접속 보안 수준을 저하시킬 수 있으므로 추가적인 조치가 필요함.")
        overall_status = "취약"

    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)


# **************************
# U-61 : FTP 서비스 비활성화 여부 점검
# **************************
def check_u61():
    title = "[U-61] FTP 서비스 비활성화 여부 점검"
    content = []
    print("  → [U-61] FTP 서비스 비활성화 여부 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : FTP 서비스(vsftpd, proftpd, pure-ftpd 등)의 설치 및 실행 여부 점검")
    content.append("점검목적 : 평문 기반 FTP 서비스 사용을 제한하여 계정 정보 유출 및 데이터 보호 수준 향상을 위함")
    content.append("보안위협 :")
    content.append("  - FTP는 계정/비밀번호 및 파일 내용을 평문으로 전송하므로,")
    content.append("    네트워크 스니핑 등에 의해 민감 정보가 유출될 수 있음.")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : FTP 서비스가 설치되지 않았거나, 설치되어 있어도 비활성화 상태")
    content.append("  - 취약 : FTP 서비스가 활성화되어 있거나 패키지가 불필요하게 설치된 상태")
    content.append("")
    content.append("1) inetd 기반 FTP 서비스 설정(/etc/inetd.conf) 확인")
    content.append("2) FTP 데몬 프로세스(vsftpd, proftpd, pure-ftpd) 실행 여부 확인")
    content.append("3) FTP 관련 패키지 설치 여부(dpkg -l) 확인")
    content.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content.append("<판단근거>")

    issues = []

    # 1) inetd 기반 FTP 서비스 점검
    content.append("1) /etc/inetd.conf 내 FTP 서비스 설정 확인")
    inetd_conf = "/etc/inetd.conf"
    if os.path.exists(inetd_conf):
        lines = read_file(inetd_conf)
        ftp_lines = []

        for line in lines:
            strip = line.strip()
            if strip.startswith("#") or not strip:
                continue
            if re.search(r'\bftp\b', strip, re.IGNORECASE):
                ftp_lines.append(strip)

        if ftp_lines:
            content.append("  - inetd 기반 FTP 서비스 항목 발견:")
            for l in ftp_lines:
                content.append(f"    · {l}")
            issues.append("- /etc/inetd.conf 에서 FTP 서비스가 활성화 상태로 설정됨")
        else:
            content.append("  - /etc/inetd.conf 내 FTP 서비스 항목 없음 (inetd 기반 FTP 미사용)")
    else:
        content.append("  - /etc/inetd.conf 파일 없음 → inetd 미사용 시스템일 가능성")

    content.append("")

    # 2) FTP 데몬 프로세스 확인
    content.append("2) FTP 데몬 프로세스 실행 여부 확인 (vsftpd, proftpd, pure-ftpd)")
    try:
        ftp_proc = os.popen("ps -ef | egrep 'vsftpd|proftpd|pure-ftpd' | grep -v grep").read().strip()
        if ftp_proc:
            content.append("  - FTP 서비스 데몬 실행 중:")
            for line in ftp_proc.splitlines():
                content.append(f"    · {line}")
            issues.append("- FTP 데몬(vsftpd/proftpd/pure-ftpd 등)이 실행 중")
        else:
            content.append("  - FTP 데몬 프로세스 미실행")
    except Exception as e:
        content.append(f"  - FTP 데몬 상태 확인 중 예외 발생: {e}")
        issues.append("- FTP 데몬 상태 확인 실패 (수동 점검 필요)")

    content.append("")

    # 3) FTP 패키지 설치 여부
    content.append("3) FTP 관련 패키지 설치 여부 확인")
    try:
        pkg_check = os.popen("dpkg -l | grep -E 'vsftpd|proftpd|pure-ftpd'").read().strip()
        if pkg_check:
            content.append("  - FTP 관련 패키지 설치 발견:")
            for line in pkg_check.splitlines():
                content.append(f"    · {line}")
            issues.append("- FTP 서비스 패키지가 설치되어 있음")
        else:
            content.append("  - FTP 관련 패키지 미설치")
    except Exception as e:
        content.append(f"  - 패키지 설치 여부 확인 중 예외 발생: {e}")
        issues.append("- FTP 패키지 설치 여부 확인 실패 (수동 점검 필요)")

    content.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    content.append("[판단]")

    if not issues:
        content.append("  - inetd 설정, FTP 데몬 프로세스, FTP 관련 패키지 설치 내역을 종합적으로 판단했을 때,")
        content.append("    현재 서버에서는 FTP 서비스를 사용하지 않는 것으로 보이며, 비암호화 FTP 서비스로 인한 위험이 낮은 상태임.")
        overall_status = "양호"
    else:
        content.append("  - 다음과 같은 FTP 관련 항목이 발견되었음:")
        content.extend([f"  {i}" for i in issues])
        content.append("")
        content.append("  - FTP는 평문 전송으로 인해 보안성이 낮으므로, 가능하면 사용을 중지하고,")
        content.append("    필요 시에는 FTPS/SFTP 등 암호화된 파일 전송 프로토콜 사용을 권고함.")
        overall_status = "취약"

    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)


# **************************
# U-62 : FTP 계정 Shell 제한 점검
# **************************
def check_u62():
    title = "[U-62] FTP 계정 Shell 제한 점검"
    content = []
    print("  → [U-62] FTP 계정 Shell 제한 점검 중...")

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content.append(title)
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : ftp 계정에 로그인 쉘이 부여되어 있는지 여부 점검")
    content.append("점검목적 : FTP 전용 계정이 쉘 로그인까지 가능한 상태가 되지 않도록 제한하기 위함")
    content.append("보안위협 :")
    content.append("  - ftp 계정에 /bin/bash, /bin/sh 등 유효한 로그인 쉘이 설정된 경우,")
    content.append("    FTP 자격 증명을 탈취한 공격자가 시스템 쉘에 직접 접근할 수 있음.")
    content.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : ftp 계정이 존재하지 않거나, 존재하더라도 쉘이 /bin/false 등 로그인 불가 쉘로 설정된 경우")
    content.append("  - 취약 : ftp 계정이 존재하며, /bin/false 외의 쉘(/bin/bash, /bin/sh 등)이 설정된 경우")
    content.append("")
    content.append("1) /etc/passwd 파일에서 'ftp' 계정 존재 여부 확인")
    content.append("2) ftp 계정의 쉘 항목(마지막 필드) 확인")
    content.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content.append("<판단근거>")

    passwd_path = "/etc/passwd"

    content.append("1) /etc/passwd 파일 존재 여부 확인")
    if not os.path.exists(passwd_path):
        content.append(f"  - {passwd_path} 파일을 찾을 수 없음.")
        content.append("")
        content.append("  [판단]")
        content.append("  - 계정 정보 파일 부재로 인해 ftp 계정 존재 여부 및 쉘 설정을 확인할 수 없음.")
        content.append("  - 보수적으로 '취약(수동 점검 필요)'으로 판단함.")
        overall_status = "취약"
        content.append("")
        content.append(f"[최종 판단] {overall_status} (수동 점검 필요)")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    lines = read_file(passwd_path)
    ftp_entry = None

    content.append("2) /etc/passwd 내 ftp 계정 엔트리 검색")
    for line in lines:
        if line.startswith("ftp:"):
            ftp_entry = line.strip()
            break

    if ftp_entry is None:
        content.append("  - ftp 계정 엔트리가 존재하지 않음.")
        content.append("")
        content.append("[판단]")
        content.append("  - ftp 전용 계정이 존재하지 않으므로, FTP 계정의 쉘 로그인에 대한 위험은 낮은 상태로 판단함.")
        overall_status = "양호"
        content.append("")
        content.append(f"[최종 판단] {overall_status}")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append(f"  - ftp 계정 엔트리: {ftp_entry}")
    content.append("")

    # 쉘 파싱
    content.append("3) ftp 계정의 쉘 항목 확인")
    try:
        shell = ftp_entry.split(":")[-1].strip()
        content.append(f"  - ftp 계정 쉘: {shell}")
    except Exception as e:
        content.append(f"  - ftp 계정 쉘 정보 파싱 중 예외 발생: {e}")
        content.append("")
        content.append("[판단]")
        content.append("  - ftp 계정의 쉘 정보를 정확히 파싱할 수 없어 상태 판단이 어려움.")
        content.append("  - 수동으로 /etc/passwd를 확인하여 ftp 계정 쉘 설정을 점검할 필요가 있음.")
        overall_status = "취약"
        content.append("")
        content.append(f"[최종 판단] {overall_status} (수동 점검 필요)")

        add_result_from_title(title, overall_status, content)
        return title, "\n".join(content)

    content.append("")
    content.append("[판단]")

    if shell == "/bin/false":
        content.append("  - ftp 계정의 쉘이 /bin/false로 설정되어 있어, 쉘 로그인이 불가능한 상태임.")
        content.append("  - FTP 전용 계정으로 적절히 제한되어 있는 것으로 판단됨.")
        overall_status = "양호"
    else:
        content.append("  - ftp 계정의 쉘이 /bin/false가 아니며, 실제 로그인 가능한 쉘일 가능성이 있음.")
        content.append(f"    (현재 쉘: {shell})")
        content.append("  - FTP 계정 자격 증명이 유출될 경우, 공격자가 시스템 쉘에 직접 접근할 수 있는 위험이 존재함.")
        content.append("  - 조치 예시: 'usermod -s /bin/false ftp' 명령으로 ftp 계정 쉘을 /bin/false로 변경")
        overall_status = "취약"

    content.append("")
    content.append(f"[최종 판단] {overall_status}")

    add_result_from_title(title, overall_status, content)
    return title, "\n".join(content)
















# =========================================================
# U-63 ~ U67 점검 함수
# =========================================================
def check_u63_ftpusers_owner_permission():
    """
    [U-63] ftpusers 파일 소유자 및 권한 설정 점검
    - 기준: ftpusers 관련 파일의 소유자가 root 이고, 권한이 640 이하인지 확인
    - Ubuntu 24.04 LTS 기준으로, 기본 FTP는 설치되지 않았을 수 있으므로
      파일이 전혀 없는 경우는 'FTP 서비스 미사용으로 간주하여 양호'로 처리.
    """
    print_check_start("U-63", "ftpusers 파일 소유자 및 권한 설정")
    name = "[U-63] ftpusers 파일 소유자 및 권한 설정"

    # 점검할 후보 파일들 (기본 FTP, ProFTP, vsFTP 등)
    candidate_paths = [
        "/etc/ftpusers",
        "/etc/ftpd/ftpusers",
        "/etc/vsftpd/ftpusers",
        "/etc/vsftpd/user_list",
        "/etc/vsftpd.ftpusers",
        "/etc/vsftpd.user_list",
    ]

    existing_files = []
    issues = []   # 취약 사유 기록

    for path in candidate_paths:
        if not os.path.exists(path):
            continue

        try:
            st = os.stat(path)
        except Exception as e:
            issues.append(f"- {path}: 파일 정보를 가져오는 중 오류 발생 ({e})")
            continue

        mode = stat.S_IMODE(st.st_mode)   # 0o644 같은 순수 퍼미션 값
        try:
            owner_name = pwd.getpwuid(st.st_uid).pw_name
        except Exception:
            owner_name = f"uid={st.st_uid}"

        existing_files.append((path, owner_name, mode))

        # 1) 소유자 root 여부
        if owner_name != "root":
            issues.append(f"- {path}: 소유자가 root가 아님 (현재 소유자: {owner_name})")

        # 2) 권한이 640 이하인지 (600, 640, 400 등은 허용)
        #    → 0o640(10진수 416) 보다 크면 과도한 권한으로 간주
        if mode > 0o640:
            issues.append(
                f"- {path}: 권한이 640 이하가 아님 (현재 권한: {oct(mode)})"
            )

    content_lines = []

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content_lines.append(name)
    content_lines.append("")
    content_lines.append("<점검사항>")
    content_lines.append("점검내용 : ftpusers 및 FTP 접근제어 설정파일의 소유자/권한 설정 확인")
    content_lines.append("점검목적 : FTP 접근제어 파일을 root만 관리하도록 하여 비인가자의 수정/우회 방지")
    content_lines.append("보안위협 : ftpusers, user_list 등의 권한이 느슨하면 공격자가 파일을 수정해")
    content_lines.append("           차단 계정을 제거하거나 우회할 수 있음")
    content_lines.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content_lines.append("<점검 방식>")
    content_lines.append("판단기준 :")
    content_lines.append("  - 양호 : ftpusers 관련 파일이 존재할 경우,")
    content_lines.append("           · 소유자: root")
    content_lines.append("           · 권한 : 640 이하 (예: 600, 640 등)")
    content_lines.append("           이며, FTP 서비스를 사용하지 않아 파일이 존재하지 않는 경우도 양호로 판단")
    content_lines.append("  - 취약 : 위 기준을 만족하지 못하는 경우 (소유자 root 아님, 권한 640 초과 등)")
    content_lines.append("")
    content_lines.append("점검 방법 :")
    content_lines.append("  1) 다음 경로의 ftpusers 관련 파일 존재 여부 확인")
    content_lines.append("     - /etc/ftpusers")
    content_lines.append("     - /etc/ftpd/ftpusers")
    content_lines.append("     - /etc/vsftpd/ftpusers")
    content_lines.append("     - /etc/vsftpd/user_list")
    content_lines.append("     - /etc/vsftpd.ftpusers")
    content_lines.append("     - /etc/vsftpd.user_list")
    content_lines.append("  2) 존재하는 각 파일에 대해 소유자/권한 확인")
    content_lines.append("     - 소유자가 root 인지 확인")
    content_lines.append("     - 권한이 640 이하(예: 600, 640 등) 인지 확인")
    content_lines.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content_lines.append("<판단근거>")

    # 3-1) 파일 존재 여부
    content_lines.append("1) ftpusers 관련 파일 존재 여부 및 기본 정보")
    if not existing_files:
        content_lines.append("  - 정의된 ftpusers 관련 파일이 존재하지 않음")
        content_lines.append("  - 일반적으로 FTP 서비스가 미사용 또는 미설치 상태인 것으로 판단됨")
        content_lines.append("")
        # 여기서는 FTP 미사용으로 보고 양호
        result_status = "양호"

        content_lines.append("  [판단]")
        content_lines.append("  - ftpusers 관련 접근제어 파일이 존재하지 않고, FTP 서비스도 미구성일 가능성이 높음.")
        content_lines.append("  - FTP 서비스를 사용하지 않는 경우에는 ftpusers 파일 부재가 보안상 문제라고 보기 어려움.")
        content_lines.append("")
        content_lines.append("  - 권장값 : 원격 파일 전송이 필요하다면 FTP 대신 SFTP/SSH 기반 전송 사용을 권장.")
        content_lines.append("  - 현재값 : FTP 미사용(또는 미설치) 상태로 판단됨.")
        content_lines.append(f"[최종 판단] {result_status}")
    else:
        content_lines.append("  - 발견된 ftpusers 관련 파일 목록:")
        for path, owner_name, mode in existing_files:
            content_lines.append(
                f"      · {path} (owner={owner_name}, mode={oct(mode)})"
            )
        content_lines.append("")

        # 3-2) 소유자/권한 기준 적합 여부
        content_lines.append("2) 소유자/권한 설정 기준 적합 여부")
        if issues:
            content_lines.append("  - 다음 항목이 기준(소유자 root, 권한 640 이하)에 부합하지 않음:")
            for issue in issues:
                content_lines.append(f"      {issue}")
            content_lines.append("")
            content_lines.append("  [판단]")
            content_lines.append("  - 일부 ftpusers 관련 접근제어 파일의 소유자 또는 권한이 보안 기준에 맞지 않아 취약함.")
            content_lines.append("")
            content_lines.append("  - 권장값 : 모든 ftpusers 관련 파일을 소유자 root, 그룹 root, 권한 640 이하로 설정하고,")
            content_lines.append("             일반 사용자가 수정/열람하지 못하도록 제한해야 함.")
            content_lines.append("  - 현재값 : 위에 나열된 파일에서 소유자/권한 설정이 기준을 만족하지 못하는 항목이 존재함.")
            result_status = "취약"
            content_lines.append(f"[최종 판단] {result_status}")
        else:
            content_lines.append("  - 발견된 모든 ftpusers 관련 파일이 소유자 root이고,")
            content_lines.append("    권한도 640 이하로 적절히 설정되어 있음.")
            content_lines.append("")
            content_lines.append("  [판단]")
            content_lines.append("  - FTP 접근제어 파일의 소유자/권한 설정이 모두 보안 기준에 적합하여,")
            content_lines.append("    비인가 사용자가 해당 파일을 수정하거나 내용을 조회할 위험이 낮음.")
            content_lines.append("")
            content_lines.append("  - 권장값 : 현재 구성 유지 및 주기적으로 파일 목록/권한을 재점검할 것.")
            content_lines.append("  - 현재값 : ftpusers 관련 파일이 모두 안전한 소유자/권한으로 설정되어 있음.")
            result_status = "양호"
            content_lines.append(f"[최종 판단] {result_status}")

    content = "\n".join(content_lines)

    # 엑셀용 데이터 연결 (엑셀 수식 문제 해결 후 사용)
    add_result_from_title(name, result_status, content_lines)

    return name, content

def check_u64_ftp_root_access():
    """
    [U-64] ftpusers 파일 설정(FTP 서비스 root 계정 접근제한) 점검

    - 기준:
      양호: FTP 서비스가 비활성화되어 있거나,
            활성화 시 root 계정 접속을 차단한 경우
      취약: FTP 서비스가 활성화되어 있고, root 계정 접속을 허용한 경우

    - 조치는 하지 않고, 상태만 진단 (양호/취약) 한다.
    - Ubuntu 24.04 LTS 기준, FTP 미사용/미설치 환경도 고려.
    """
    print_check_start("U-64", "FTP root 계정 접근 제한 설정 점검")
    name = "[U-64] FTP root 계정 접근 제한 설정 점검"

    # ------------------------------------------------------------------
    # 1. FTP 서비스 활성 여부 판단 (간단 버전)
    #    - vsftpd, proftpd, in.ftpd, pure-ftpd 등 프로세스 존재 여부
    # ------------------------------------------------------------------
    ftp_daemons = ["vsftpd", "proftpd", "in.ftpd", "pure-ftpd", "pure-ftpd-wrapper"]
    ftp_running = False
    ps_output = ""

    try:
        completed = subprocess.run(
            ["ps", "-eo", "comm"],
            text=True,
            capture_output=True,
            check=False,
        )
        ps_output = completed.stdout.splitlines()
        for line in ps_output:
            cmd = line.strip()
            if cmd in ftp_daemons:
                ftp_running = True
                break
    except Exception:
        ftp_running = False

    # ------------------------------------------------------------------
    # 2. root 계정이 차단 리스트에 올라가 있는지 확인
    # ------------------------------------------------------------------
    banlist_files = [
        "/etc/ftpusers",
        "/etc/ftpd/ftpusers",
        "/etc/vsftpd/ftpusers",
        "/etc/vsftpd.ftpusers",
        "/etc/vsftpd/user_list",
        "/etc/vsftpd.user_list",
    ]

    existing_ban_files = []
    root_blocked_in_banlist = False
    banfile_details = []

    for path in banlist_files:
        if not os.path.exists(path):
            continue

        existing_ban_files.append(path)
        try:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                lines = f.readlines()
        except Exception as e:
            banfile_details.append(f"- {path}: 파일 읽기 중 오류 발생 ({e})")
            continue

        file_has_root = False

        for line in lines:
            s = line.strip()
            if not s or s.startswith("#"):
                continue
            first_token = s.split()[0]
            if first_token == "root":
                file_has_root = True
                root_blocked_in_banlist = True
                break

        mode_str = ""
        try:
            st = os.stat(path)
            mode = stat.S_IMODE(st.st_mode)
            owner_name = pwd.getpwuid(st.st_uid).pw_name
            mode_str = f"(owner={owner_name}, mode={oct(mode)})"
        except Exception:
            mode_str = "(권한/소유자 정보 조회 실패)"

        if file_has_root:
            banfile_details.append(f"- {path} {mode_str} → root 계정 차단 목록에 등록됨")
        else:
            banfile_details.append(f"- {path} {mode_str} → root 계정 미등록(또는 주석 처리만 존재)")

    # ------------------------------------------------------------------
    # 3. ProFTP 설정에서 RootLogin on/off 여부 확인
    # ------------------------------------------------------------------
    proftpd_conf_paths = [
        "/etc/proftpd.conf",
        "/etc/proftpd/proftpd.conf",
    ]
    proftpd_root_allowed = False
    proftpd_root_blocked = False
    proftpd_details = []

    for path in proftpd_conf_paths:
        if not os.path.exists(path):
            continue

        try:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                lines = f.readlines()
        except Exception as e:
            proftpd_details.append(f"- {path}: 파일 읽기 중 오류 발생 ({e})")
            continue

        for line in lines:
            s = line.strip()
            if not s or s.startswith("#"):
                continue
            if "RootLogin" in s:
                parts = s.split()
                if len(parts) >= 2 and parts[0] == "RootLogin":
                    if parts[1].lower() == "on":
                        proftpd_root_allowed = True
                        proftpd_details.append(f"- {path}: '{s}' → root FTP 허용 (RootLogin on)")
                    elif parts[1].lower() == "off":
                        proftpd_root_blocked = True
                        proftpd_details.append(f"- {path}: '{s}' → root FTP 차단 (RootLogin off)")
                else:
                    proftpd_details.append(f"- {path}: '{s}' (RootLogin 형식 파악 불가)")

    # ------------------------------------------------------------------
    # 4. 리포트(양식: U-35 스타일)
    # ------------------------------------------------------------------
    content_lines = []

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content_lines.append(name)
    content_lines.append("")
    content_lines.append("<점검사항>")
    content_lines.append("점검내용 : FTP 서비스 사용 시 root 계정의 직접 FTP 접속 허용 여부 점검")
    content_lines.append("점검목적 : root 계정 비밀번호가 평문 전송(스니핑)에 의해 노출되는 것을 방지하기 위함")
    content_lines.append("보안위협 : root 계정 FTP 접속을 허용하면 네트워크 상에서 비밀번호가 평문으로 노출될 수 있어")
    content_lines.append("           시스템 전체 장악으로 이어질 수 있음")
    content_lines.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content_lines.append("<점검 방식>")
    content_lines.append("판단기준 :")
    content_lines.append("  - 양호 :")
    content_lines.append("      · FTP 서비스가 비활성화되어 있거나,")
    content_lines.append("      · FTP 서비스를 사용할 경우 root 계정 접속을 명시적으로 차단한 경우")
    content_lines.append("  - 취약 : FTP 서비스가 활성화되어 있고, root 계정 접속을 허용한 경우")
    content_lines.append("")
    content_lines.append("점검 방법 :")
    content_lines.append("  1) vsftpd, proftpd, in.ftpd, pure-ftpd 등 FTP 데몬 프로세스 동작 여부 확인")
    content_lines.append("  2) /etc/ftpusers, /etc/vsftpd/user_list 등 차단 리스트 파일에서 root 계정 포함 여부 확인")
    content_lines.append("  3) ProFTP 설정 파일에서 RootLogin on/off 설정값 확인")
    content_lines.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content_lines.append("<판단근거>")

    # 3-1) FTP 서비스 동작 여부
    content_lines.append("1) FTP 서비스 동작 여부 확인")
    if ftp_running:
        content_lines.append("  - ps 결과: FTP 관련 데몬(vsftpd/proftpd/in.ftpd/pure-ftpd 등)이 동작 중으로 판단됨.")
    else:
        content_lines.append("  - ps 결과: FTP 관련 데몬이 발견되지 않음 (FTP 서비스 비활성 또는 미설치 가능).")
    content_lines.append("")

    # 3-2) 차단 리스트 파일 점검
    content_lines.append("2) ftpusers / user_list 등 차단 리스트 파일 점검")
    if existing_ban_files:
        for line in banfile_details:
            content_lines.append(f"  {line}")
    else:
        content_lines.append("  - 정의된 경로에 ftpusers / user_list 등 차단 리스트 파일이 존재하지 않음.")
    content_lines.append("")

    # 3-3) ProFTP 설정 점검
    content_lines.append("3) ProFTP 설정 파일 내 RootLogin 설정 점검")
    if proftpd_details:
        for line in proftpd_details:
            content_lines.append(f"  {line}")
    else:
        content_lines.append("  - ProFTP 관련 설정 파일을 찾지 못했거나, RootLogin 설정이 존재하지 않음.")
    content_lines.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    # 1) FTP 서비스도 없고, 관련 설정/차단 파일도 사실상 없는 경우 → FTP 미사용으로 양호
    if (not ftp_running) and (not existing_ban_files) and (not proftpd_details):
        content_lines.append("4) 종합 판단")
        content_lines.append("  [판단]")
        content_lines.append("  - FTP 서비스가 동작하지 않고, root 계정과 관련된 FTP 설정/차단 파일도 없어,")
        content_lines.append("    현재 시스템에서는 FTP를 사용하지 않는 것으로 판단된다.")
        content_lines.append("")
        content_lines.append("  - 권장값 : 파일 전송이 필요한 경우 FTP 대신 SFTP/SSH 기반 전송 방식을 사용할 것.")
        content_lines.append("  - 현재값 : FTP 미사용(또는 미설치) 상태로, root 계정 FTP 접속 허용에 따른 위험은 없음.")
        result_status = "양호"
        content_lines.append(f"[최종 판단] {result_status}")

    else:
        content_lines.append("4) 종합 판단")
        # root가 차단 리스트에 있거나, ProFTP에서 RootLogin off → 양호
        if root_blocked_in_banlist or proftpd_root_blocked:
            content_lines.append("  [판단]")
            content_lines.append("  - FTP 서비스/설정이 존재하지만, root 계정에 대한 FTP 접속이 차단된 상태로 확인된다.")
            if root_blocked_in_banlist:
                content_lines.append("    · ftpusers 또는 user_list 등에 root 계정이 차단 계정으로 등록되어 있음.")
            if proftpd_root_blocked:
                content_lines.append("    · ProFTP 설정에서 RootLogin off 로 설정되어 root FTP 로그인이 차단되어 있음.")
            content_lines.append("")
            content_lines.append("  - 권장값 : 현재와 같이 root 계정 FTP 로그인을 차단하는 구성을 유지하고,")
            content_lines.append("             주기적으로 설정 파일(ftpusers, user_list, proftpd.conf 등)을 재점검할 것.")
            content_lines.append("  - 현재값 : root 계정의 FTP 접속 차단이 적절히 구성된 것으로 판단됨.")
            result_status = "양호"
            content_lines.append(f"[최종 판단] {result_status}")

        else:
            # root 차단을 확인 못 했는데 FTP가 돌거나, RootLogin on 이면 → 취약
            if ftp_running or proftpd_root_allowed:
                content_lines.append("  [판단]")
                content_lines.append("  - FTP 서비스가 활성화되어 있거나 관련 설정이 존재하지만,")
                content_lines.append("    root 계정에 대한 FTP 접속 차단 설정을 확인하지 못하였다.")
                if proftpd_root_allowed:
                    content_lines.append("    · ProFTP 설정에서 RootLogin on 으로 설정되어 있어 root FTP 로그인이 허용되는 상태임.")
                content_lines.append("")
                content_lines.append("  - 권장값 :")
                content_lines.append("    · ftpusers 또는 user_list 등 차단 파일에 root 계정을 등록하여,")
                content_lines.append("      root 계정의 직접 FTP 접속을 차단해야 함.")
                content_lines.append("    · ProFTP 사용 시 RootLogin off 설정을 적용하여 root FTP 로그인을 금지해야 함.")
                content_lines.append("  - 현재값 : root 계정이 FTP로 직접 접속 가능한 상태일 가능성이 있어 보안상 취약함.")
                result_status = "취약"
                content_lines.append(f"[최종 판단] {result_status}")
            else:
                # 서비스 동작 여부는 애매하지만 설정 파일은 있고 root 차단은 없음 → 보수적으로 취약
                content_lines.append("  [판단]")
                content_lines.append("  - FTP 관련 설정 파일은 존재하지만, root 계정 차단 설정을 확인하지 못하였으며,")
                content_lines.append("    향후 FTP 서비스 활성화 시 root 계정이 그대로 접속 가능할 위험이 있다.")
                content_lines.append("")
                content_lines.append("  - 권장값 :")
                content_lines.append("    · 미리 ftpusers 또는 user_list 등에 root 계정을 차단 계정으로 등록하여,")
                content_lines.append("      잠재적인 root 계정 FTP 접속 가능성을 제거해야 함.")
                content_lines.append("  - 현재값 : 구성 상태가 불명확하여, 보수적으로 '취약'으로 판단함.")
                result_status = "취약"
                content_lines.append(f"[최종 판단] {result_status}")

    content = "\n".join(content_lines)
    # 엑셀용 요약 연동 (필요 시 주석 해제)
    add_result_from_title(name, result_status, content_lines)

    return name, content

def check_u65_at_service_permission():
    """
    [U-65] at 서비스 권한 설정 점검

    - 기준:
      양호 : at 명령어 일반사용자 금지 및 at 관련 파일 640 이하인 경우
      취약 : at 명령어 일반사용자 사용가능하거나, at 관련 파일 640 이상인 경우

    - 실제 시스템 조치는 하지 않고, 상태만 점검하여 '양호' 또는 '취약'으로 판단.
    - Ubuntu 24.04 LTS 기준, at 관련 주요 파일:
      - 실행 파일: /usr/bin/at
      - 설정 파일: /etc/at.allow, /etc/at.deny
    """
    print_check_start("U-65", "at 서비스 권한 설정 점검")
    name = "[U-65] at 서비스 권한 설정 점검"

    at_bin_path = "/usr/bin/at"
    at_conf_paths = [
        "/etc/at.allow",
        "/etc/at.deny",
    ]

    # -------------------------------------------------------------
    # 0. 리포트 뼈대 (U-35 스타일)
    # -------------------------------------------------------------
    content_lines = []

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content_lines.append(name)
    content_lines.append("")
    content_lines.append("<점검사항>")
    content_lines.append("점검내용 : at 명령어 및 at 관련 설정 파일의 소유자/권한 설정 점검")
    content_lines.append("점검목적 : 관리자(root) 외 일반 사용자의 at(예약 작업) 사용을 제한하여,")
    content_lines.append("           고의 또는 실수로 인한 불법 예약 작업 실행을 방지하기 위함")
    content_lines.append("보안위협 : at 명령어를 일반 사용자도 자유롭게 사용할 수 있으면,")
    content_lines.append("           악의적인 예약 작업 등록을 통해 시스템 자원 고갈, 악성 스크립트 실행 등이 가능함")
    content_lines.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content_lines.append("<점검 방식>")
    content_lines.append("판단기준 :")
    content_lines.append("  - 양호 :")
    content_lines.append("      · at 명령어가 일반 사용자에게 직접 실행되지 않도록 제한되어 있고,")
    content_lines.append("      · at 관련 설정 파일(/etc/at.allow, /etc/at.deny)의 권한이 640 이하인 경우")
    content_lines.append("  - 취약 :")
    content_lines.append("      · at 명령어를 일반 사용자가 실행할 수 있거나,")
    content_lines.append("      · at 관련 설정 파일의 권한이 640을 초과하거나 others 권한이 존재하는 경우")
    content_lines.append("")
    content_lines.append("점검 방법 :")
    content_lines.append("  1) /usr/bin/at 실행 파일 존재 여부 및 소유자/권한(특히 others 실행 권한) 확인")
    content_lines.append("  2) /etc/at.allow, /etc/at.deny 파일 존재 여부 및 소유자/권한(640 이하 여부) 확인")
    content_lines.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content_lines.append("<판단근거>")

    # -------------------------------------------------------------
    # 1) /usr/bin/at 실행 파일 점검
    # -------------------------------------------------------------
    binary_exists = os.path.exists(at_bin_path)
    binary_secure = False
    binary_detail = ""

    content_lines.append("1) /usr/bin/at 실행 파일 점검")

    if not binary_exists:
        # at 명령어 자체가 없으면, at 서비스를 사용하지 않는 것으로 보고 양호 방향
        content_lines.append(f"  - {at_bin_path} 파일이 존재하지 않음 → at 서비스 미사용 또는 미설치 상태로 판단.")
        content_lines.append("  - at 명령어를 통한 예약 작업 실행 경로가 없어, 본 항목 기준에서는 보안상 위험이 없음.")
        binary_detail = "at 실행 파일 미존재"
        binary_secure = True
    else:
        try:
            st = os.stat(at_bin_path)
            mode = stat.S_IMODE(st.st_mode)
            owner_name = pwd.getpwuid(st.st_uid).pw_name
            mode_str = oct(mode)

            # others 실행 권한 여부
            others_exec = bool(mode & stat.S_IXOTH)

            content_lines.append(f"  - 경로   : {at_bin_path}")
            content_lines.append(f"  - 소유자 : {owner_name}")
            content_lines.append(f"  - 권한   : {mode_str}")

            # 기준:
            #  - 소유자: root
            #  - others 실행 권한 없음 (일반 사용자 실행 불가)
            if owner_name == "root" and not others_exec:
                content_lines.append("  → 소유자가 root이고, 일반 사용자(others)에 실행 권한이 없어")
                content_lines.append("    at 명령어 일반 사용자 직접 실행 금지 상태로 판단.")
                binary_secure = True
            else:
                if owner_name != "root":
                    content_lines.append("  → 소유자가 root가 아니어서, at 실행 파일 관리 주체가 불명확함.")
                if others_exec:
                    content_lines.append("  → others에 실행 권한이 있어 일반 사용자도 at 명령어를 사용할 수 있는 상태로 취약.")
                binary_secure = False

            binary_detail = f"owner={owner_name}, mode={mode_str}, others_exec={others_exec}"

        except Exception as e:
            content_lines.append(f"  - {at_bin_path} 파일 정보 조회 중 오류 발생: {e}")
            binary_secure = False
            binary_detail = f"파일 정보 조회 실패: {e}"

    content_lines.append("")

    # -------------------------------------------------------------
    # 2) at 관련 설정 파일(at.allow, at.deny) 점검
    # -------------------------------------------------------------
    content_lines.append("2) at 접근제어 설정 파일(at.allow, at.deny) 점검")

    conf_exists = False
    conf_secure = True   # 하나라도 취약하면 False로 바꿈
    conf_details = []

    for path in at_conf_paths:
        if not os.path.exists(path):
            conf_details.append(f"  - {path}: 파일 없음")
            continue

        conf_exists = True
        try:
            st = os.stat(path)
            mode = stat.S_IMODE(st.st_mode)
            owner_name = pwd.getpwuid(st.st_uid).pw_name
            mode_str = oct(mode)

            # others 권한 체크 (640 이하를 만족하려면 others 권한이 없어야 함)
            others_perm = mode & 0o007  # others r/w/x
            secure_here = (owner_name == "root" and others_perm == 0 and mode <= 0o640)

            if secure_here:
                conf_details.append(
                    f"  - {path}: owner={owner_name}, mode={mode_str} → 기준(소유자 root, 권한 640 이하)을 만족함."
                )
            else:
                conf_details.append(
                    f"  - {path}: owner={owner_name}, mode={mode_str} → 소유자 또는 권한이 기준(640 이하)을 만족하지 못함."
                )
                conf_secure = False

        except Exception as e:
            conf_details.append(f"  - {path}: 파일 정보 조회 중 오류 발생: {e}")
            conf_secure = False

    if not conf_exists:
        conf_details.append("  - at 관련 설정 파일(at.allow, at.deny)이 모두 존재하지 않음.")
        conf_details.append("  - at 사용에 대한 명시적인 접근제어 정책이 설정되어 있지 않을 수 있어, 보수적으로 취약으로 간주.")
        conf_secure = False

    content_lines.extend(conf_details)
    content_lines.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    content_lines.append("3) 최종 판단")

    if not binary_exists:
        # 아예 at을 쓰지 않는 시스템
        content_lines.append("  [판단]")
        content_lines.append("  - /usr/bin/at 실행 파일이 존재하지 않아 at 서비스가 미사용/미설치 상태로 판단된다.")
        content_lines.append("  - at 기반 예약 작업 실행 경로가 없으므로, 본 항목 기준에서는 보안상 특별한 위험이 없다.")
        content_lines.append("")
        content_lines.append("  - 권장값 : 예약 작업이 필요할 경우, at 대신 cron 등 다른 메커니즘 사용 시에도")
        content_lines.append("             접근제어 및 권한 설정을 적절히 구성해야 함.")
        content_lines.append("  - 현재값 : at 서비스 미사용 상태로, at로 인한 보안 취약점은 존재하지 않는 것으로 판단.")
        result_status = "양호"
        content_lines.append(f"[최종 판단] {result_status}")
    else:
        if binary_secure and conf_secure:
            content_lines.append("  [판단]")
            content_lines.append("  - at 실행 파일의 소유자/권한이 적절하게 설정되어 있고,")
            content_lines.append("    at.allow / at.deny 설정 파일 또한 소유자 root, 권한 640 이하로 보호되고 있다.")
            content_lines.append("")
            content_lines.append("  - 권장값 : 현재와 같이 일반 사용자 at 사용을 제한하고,")
            content_lines.append("             at 관련 파일의 권한을 주기적으로 점검하여 변경 여부를 확인할 것.")
            content_lines.append("  - 현재값 : at 명령어 및 관련 설정 파일이 기준을 만족하므로 '양호'로 판단.")
            result_status = "양호"
            content_lines.append(f"[최종 판단] {result_status}")
        else:
            content_lines.append("  [판단]")
            content_lines.append("  - at 실행 파일 또는 at 접근제어 설정 파일의 소유자/권한이 기준을 만족하지 못한다.")
            if not binary_secure:
                content_lines.append("    · /usr/bin/at의 소유자가 root가 아니거나, 일반 사용자(others)에 실행 권한이 부여되어 있을 수 있다.")
            if not conf_secure:
                content_lines.append("    · /etc/at.allow, /etc/at.deny 파일의 권한이 640을 초과하거나,")
                content_lines.append("      해당 파일들이 존재하지 않아 at 사용에 대한 명시적인 접근제어 정책이 부재할 수 있다.")
            content_lines.append("")
            content_lines.append("  - 권장값 :")
            content_lines.append("    · /usr/bin/at 소유자를 root로 설정하고, 일반 사용자(others)에 대한 실행 권한을 제거해야 한다.")
            content_lines.append("      예) chown root /usr/bin/at ; chmod 4750 /usr/bin/at")
            content_lines.append("    · /etc/at.allow, /etc/at.deny 파일이 존재하는 경우 소유자를 root로,")
            content_lines.append("      권한을 640(-rw-r-----) 이하로 설정하여 일반 사용자 접근을 제한해야 한다.")
            content_lines.append("  - 현재값 : 위 항목 중 하나 이상이 기준에 부합하지 않아 '취약'으로 판단.")
            result_status = "취약"
            content_lines.append(f"[최종 판단] {result_status}")

    content = "\n".join(content_lines)

    # 엑셀 연동 (필요 시 주석 해제)
    add_result_from_title(name, result_status, content_lines)

    return name, content

def check_u66_snmp_service_status():
    """
    [U-66] SNMP 서비스 구동 점검

    - 기준:
      양호 : SNMP 서비스를 사용하지 않는 경우
      취약 : SNMP 서비스를 사용하는 경우

    - Ubuntu 24.04 LTS 기준으로 SNMP 데몬(snmpd 등) 구동 여부 및 systemctl 상태를 점검한다.
    - 실제 SNMP 서비스 중지/설정 변경은 수행하지 않고, 상태만 진단한다.
    """
    print_check_start("U-66", "SNMP 서비스 구동 점검")
    name = "[U-66] SNMP 서비스 구동 점검"

    content_lines = []

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content_lines.append(name)
    content_lines.append("")
    content_lines.append("<점검사항>")
    content_lines.append("점검내용 : SNMP 서비스(snmpd 등) 활성화 여부 점검")
    content_lines.append("점검목적 : 불필요한 SNMP 서비스 활성화로 인한 시스템 정보 노출 및 불법 수정 위험을 방지하기 위함")
    content_lines.append("보안위협 : SNMP를 통해 시스템의 주요 정보가 외부로 유출되거나,")
    content_lines.append("           설정 정보가 비인가자에 의해 변경될 수 있음")
    content_lines.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content_lines.append("<점검 방식>")
    content_lines.append("판단기준 :")
    content_lines.append("  - 양호 : SNMP 서비스를 사용하지 않는 경우 (데몬 미구동/비활성화)")
    content_lines.append("  - 취약 : SNMP 서비스를 사용하는 경우 (데몬 구동 중)")
    content_lines.append("")
    content_lines.append("점검 방법 :")
    content_lines.append("  1) ps 명령을 활용하여 snmpd, snmptrapd 등 SNMP 관련 프로세스 구동 여부 확인")
    content_lines.append("  2) systemctl is-active / is-enabled snmpd 결과를 통해 서비스 활성/비활성 상태 확인")
    content_lines.append("  3) 필요 시 수동으로 systemctl status snmpd, ps -ef | grep -i snmpd 등을 통해 상세 상태 확인")
    content_lines.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content_lines.append("<판단근거>")

    # -------------------------------------------------------------
    # 1) ps 명령을 활용한 SNMP 프로세스 구동 여부 점검
    # -------------------------------------------------------------
    content_lines.append("1) SNMP 관련 프로세스(ps 출력) 점검")

    snmp_processes = []
    ps_error = None

    try:
        ps_result = subprocess.run(
            ["ps", "-eo", "pid,comm,args"],
            capture_output=True,
            text=True
        )
        if ps_result.returncode != 0:
            ps_error = ps_result.stderr.strip()
        else:
            for line in ps_result.stdout.splitlines():
                lower = line.lower()
                # 대표적인 SNMP 데몬 이름들: snmpd, snmptrapd 등
                if ("snmpd" in lower or "snmptrapd" in lower) and "ps -eo" not in lower:
                    snmp_processes.append(line.strip())
    except FileNotFoundError:
        ps_error = "ps 명령어를 찾을 수 없음 (컨테이너/특수 환경일 수 있음)"
    except Exception as e:
        ps_error = f"ps 실행 중 예외 발생: {e}"

    if ps_error:
        content_lines.append(f"  - ps 실행 중 오류/경고: {ps_error}")
    else:
        if not snmp_processes:
            content_lines.append("  - SNMP 관련 프로세스(snmpd, snmptrapd 등)가 ps 출력에서 발견되지 않음.")
        else:
            content_lines.append("  - SNMP 관련 프로세스 발견 (예시):")
            for p in snmp_processes[:20]:
                content_lines.append(f"      {p}")
            if len(snmp_processes) > 20:
                content_lines.append(f"      ... (총 {len(snmp_processes)}개 프로세스)")

    content_lines.append("")

    # -------------------------------------------------------------
    # 2) systemctl 상태를 통한 snmpd 서비스 구동 여부 점검
    # -------------------------------------------------------------
    content_lines.append("2) systemctl을 이용한 snmpd 서비스 상태 점검 (Ubuntu 24.04 기준)")

    systemctl_active = None   # "active", "inactive", "unknown", "not-found" 등
    systemctl_enabled = None  # "enabled", "disabled", "unknown", "not-found"
    systemctl_error_active = None
    systemctl_error_enabled = None

    # snmpd 활성 상태 (is-active)
    try:
        result_active = subprocess.run(
            ["systemctl", "is-active", "snmpd"],
            capture_output=True,
            text=True
        )
        out_active = result_active.stdout.strip()
        if result_active.returncode == 0:
            systemctl_active = out_active
        else:
            systemctl_active = out_active if out_active else "not-found"
            if result_active.stderr:
                systemctl_error_active = result_active.stderr.strip()
    except FileNotFoundError:
        systemctl_error_active = "systemctl 명령어를 찾을 수 없음 (systemd 미사용 환경일 수 있음)"
        systemctl_active = "unknown"
    except Exception as e:
        systemctl_error_active = f"systemctl is-active 실행 중 예외 발생: {e}"
        systemctl_active = "unknown"

    # snmpd 부팅 시 자동 시작 여부 (is-enabled)
    try:
        result_enabled = subprocess.run(
            ["systemctl", "is-enabled", "snmpd"],
            capture_output=True,
            text=True
        )
        out_enabled = result_enabled.stdout.strip()
        if result_enabled.returncode == 0:
            systemctl_enabled = out_enabled  # enabled / disabled / static 등
        else:
            systemctl_enabled = out_enabled if out_enabled else "not-found"
            if result_enabled.stderr:
                systemctl_error_enabled = result_enabled.stderr.strip()
    except FileNotFoundError:
        systemctl_error_enabled = "systemctl 명령어를 찾을 수 없음 (systemd 미사용 환경일 수 있음)"
        systemctl_enabled = "unknown"
    except Exception as e:
        systemctl_error_enabled = f"systemctl is-enabled 실행 중 예외 발생: {e}"
        systemctl_enabled = "unknown"

    content_lines.append(f"  - snmpd 서비스 is-active 결과 : {systemctl_active}")
    if systemctl_error_active:
        content_lines.append(f"    (참고: {systemctl_error_active})")

    content_lines.append(f"  - snmpd 서비스 is-enabled 결과: {systemctl_enabled}")
    if systemctl_error_enabled:
        content_lines.append(f"    (참고: {systemctl_error_enabled})")

    content_lines.append("")
    content_lines.append("※ 수동 점검 예시 명령:")
    content_lines.append("   - ps -ef | grep -i snmpd")
    content_lines.append("   - systemctl status snmpd 2>/dev/null")
    content_lines.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    content_lines.append("3) 최종 판단")

    # SNMP 서비스를 '사용 중'으로 판단하는 경우:
    #   - ps 결과에서 snmpd/snmptrapd 관련 프로세스가 발견되었거나
    #   - systemctl is-active snmpd 가 'active' 또는 'activating' 인 경우
    snmp_running_by_ps = len(snmp_processes) > 0
    snmp_running_by_systemctl = systemctl_active in ("active", "activating")

    if snmp_running_by_ps or snmp_running_by_systemctl:
        # SNMP 사용 중 → 취약
        content_lines.append("  [판단]")
        if snmp_running_by_ps:
            content_lines.append("  - ps 명령어 결과에서 SNMP 관련 데몬(snmpd, snmptrapd 등)이 실행 중인 것으로 확인됨.")
        if snmp_running_by_systemctl:
            content_lines.append(f"  - systemctl is-active snmpd 결과가 '{systemctl_active}' 상태로, SNMP 서비스가 활성화된 상태임.")
        content_lines.append("")
        content_lines.append("  - 권장값 : SNMP 서비스를 사용하지 않는 환경에서는 snmpd 서비스를 중지하고 비활성화해야 함.")
        content_lines.append("  - 현재값 : SNMP 서비스가 활성화되어 있어, 시스템 정보 노출 및 설정 변경 위험이 존재함.")
        content_lines.append("")
        content_lines.append("  - 조치예시 :")
        content_lines.append("      · systemctl stop snmpd")
        content_lines.append("      · systemctl disable snmpd")
        content_lines.append("      · 부득이하게 SNMP를 사용해야 하는 경우, community string을 강력하게 설정하고,")
        content_lines.append("        접근 통제(ACL), 관리망 분리 등 추가 보안조치를 적용해야 함.")
        result_status = "취약"
        content_lines.append(f"[최종 판단] {result_status}")
    else:
        # SNMP 미사용 → 양호
        content_lines.append("  [판단]")
        content_lines.append("  - ps 및 systemctl 점검 결과, SNMP 데몬(snmpd 등)이 구동 중인 것으로 보이지 않음.")
        if systemctl_active in ("inactive", "failed", "not-found", "unknown"):
            content_lines.append(f"  - systemctl is-active snmpd 결과가 '{systemctl_active}' 상태로, 서비스가 활성 상태가 아님.")
        content_lines.append("")
        content_lines.append("  - 권장값 : 필요하지 않은 경우 SNMP 서비스를 설치/구성하지 않고,")
        content_lines.append("             향후 설치 시에도 최소 권한과 접근 통제를 적용해야 함.")
        content_lines.append("  - 현재값 : SNMP 서비스를 사용하지 않는 것으로 판단되어 '양호'로 분류함.")
        result_status = "양호"
        content_lines.append(f"[최종 판단] {result_status}")

    content = "\n".join(content_lines)

    # 엑셀용 연동 (필요 시 주석 해제)
    add_result_from_title(name, result_status, content_lines)

    return name, content

def check_u67_snmp_community_string():
    """
    [U-67] SNMP 서비스 Community String의 복잡성 설정 점검

    - 기준:
      양호 : SNMP Community 이름이 public, private 이 아닌 경우
      취약 : SNMP Community 이름이 public, private 인 경우

    - Ubuntu 24.04 LTS 기준으로 /etc/snmp/snmpd.conf 등에서
      community string(public/private) 사용 여부를 점검한다.
    - SNMP 설정파일을 읽기만 하고, 실제로 수정/조치는 하지 않는다.
    """
    print_check_start("U-67", "SNMP Community String 복잡성 설정 점검")
    name = "[U-67] SNMP Community String 복잡성 설정 점검"

    content_lines = []

    # =====================================================
    # 1. 점검사항
    # =====================================================
    content_lines.append(name)
    content_lines.append("")
    content_lines.append("<점검사항>") 
    content_lines.append("점검내용 : SNMP Community String이 기본값(public/private)으로 설정되어 있는지 확인")
    content_lines.append("점검목적 : 기본 커뮤니티명(public/private) 사용을 금지하여 SNMP를 통한 시스템 정보 유출 및 설정 변경 공격을 방지")
    content_lines.append("보안위협 : 기본 커뮤니티명을 사용하는 경우, 누구나 쉽게 SNMP에 접근하여")
    content_lines.append("           시스템 정보 조회/수정, 관리자 권한 탈취, DoS 공격 등 다양한 공격이 가능함")
    content_lines.append("")
    content_lines.append("판단기준 :")
    content_lines.append("  - 양호 : SNMP Community 이름이 public, private 이 아닌 경우")
    content_lines.append("  - 취약 : SNMP Community 이름이 public, private 인 경우")
    content_lines.append("")

    # =====================================================
    # 2. 점검 방식
    # =====================================================
    content_lines.append("<점검 방식>")
    content_lines.append("1) SNMP 설정 파일 위치 확인")
    content_lines.append("   - 기본 경로: /etc/snmp/snmpd.conf")
    content_lines.append("   - /etc/snmp 디렉터리 전체를 탐색하여 *.conf 파일을 추가로 수집")
    content_lines.append("")
    content_lines.append("2) 각 설정 파일 내용 분석")
    content_lines.append("   - 주석 및 공백 라인을 제외한 실제 설정 라인에서")
    content_lines.append("     public, private 문자열이 Community String으로 사용되는지 여부를 확인")
    content_lines.append("   - rocommunity, rwcommunity, com2sec 등 키워드가 포함된 라인을 우선적으로 점검")
    content_lines.append("")
    content_lines.append("3) 보안 판단")
    content_lines.append("   - 하나라도 public/private 커뮤니티명을 사용하는 설정이 발견되면 '취약'")
    content_lines.append("   - 발견되지 않으면 '양호'")
    content_lines.append("")
    content_lines.append("※ 수동 점검 예시 명령:")
    content_lines.append("   - grep -i 'public\\|private' /etc/snmp/snmpd.conf 2>/dev/null")
    content_lines.append("   - grep -i 'rocommunity\\|rwcommunity\\|com2sec' /etc/snmp/snmpd.conf 2>/dev/null")
    content_lines.append("")

    # =====================================================
    # 3. 판단근거
    # =====================================================
    content_lines.append("<판단근거>")

    # -----------------------------------------------------
    # 1) 점검 대상 SNMP 설정 파일 목록 수집
    # -----------------------------------------------------
    content_lines.append("1) SNMP 설정파일 탐색 결과")

    snmp_conf_files = []

    # 대표 경로 먼저 체크
    default_paths = [
        "/etc/snmp/snmpd.conf",
    ]
    for p in default_paths:
        if os.path.exists(p):
            snmp_conf_files.append(p)

    # /etc/snmp 전체를 훑어서 *.conf 파일 추가 (중복 제외)
    snmp_root = "/etc/snmp"
    if os.path.isdir(snmp_root):
        try:
            for root, dirs, files in os.walk(snmp_root):
                for fname in files:
                    if fname.endswith(".conf"):
                        full_path = os.path.join(root, fname)
                        if full_path not in snmp_conf_files:
                            snmp_conf_files.append(full_path)
        except Exception:
            # os.walk 실패해도 치명적이지 않으므로 무시
            pass

    if not snmp_conf_files:
        content_lines.append("  - /etc/snmp/snmpd.conf 및 /etc/snmp/*.conf 파일을 찾지 못함.")
        content_lines.append("  - 일반적으로 SNMP 서비스를 사용하지 않거나, 다른 경로를 사용할 수 있음.")
        content_lines.append("")
        content_lines.append("  [판단]")
        content_lines.append("  - 본 스크립트 기준 경로에서 SNMP 설정 파일이 존재하지 않아,")
        content_lines.append("    기본 커뮤니티명(public/private)을 사용하는 환경으로 보이지 않음.")
        content_lines.append("")
        content_lines.append("  - 권장값 : SNMP를 사용하지 않거나, 사용 시에는 복잡한 커뮤니티명을 사용해야 함.")
        content_lines.append("  - 현재값 : 표준 경로 기준으로 SNMP 설정 파일이 없으므로, SNMP 미사용 또는 별도 구성 환경으로 판단.")
        result_status = "양호"
        content_lines.append(f"[최종 판단] {result_status}")
        content = "\n".join(content_lines)
        # 엑셀 연동 시 사용
        add_result_from_title(name, result_status, content_lines)
        return name, content

    content_lines.append("  - 점검 대상 SNMP 설정파일 목록:")
    for f in snmp_conf_files:
        content_lines.append(f"      * {f}")
    content_lines.append("")

    # -----------------------------------------------------
    # 2) 설정 파일에서 기본 Community String 사용 여부 점검
    # -----------------------------------------------------
    content_lines.append("2) SNMP 설정파일 내 기본 Community String(public/private) 사용 여부 분석")

    weak_entries = []   # 취약 패턴 발견 목록
    read_errors = []    # 파일 읽기 실패 목록

    # public/private를 토큰 단위로 검사하기 위한 정규식
    token_split_pattern = re.compile(r'[\s,]+')
    # 실제 community 관련 설정 키워드
    community_keywords = ("rocommunity", "rwcommunity", "community", "com2sec", "rouser")

    for conf_path in snmp_conf_files:
        try:
            with open(conf_path, "r", encoding="utf-8", errors="ignore") as f:
                lines = f.readlines()
        except Exception as e:
            read_errors.append((conf_path, str(e)))
            continue

        for idx, raw_line in enumerate(lines, start=1):
            line = raw_line.rstrip("\n")

            stripped = line.strip()
            # 빈 줄 / 전체가 주석인 줄은 스킵
            if not stripped or stripped.startswith("#"):
                continue

            # inline 주석 제거: '#' 기준으로 앞부분만 실제 설정으로 취급
            config_part = stripped.split("#", 1)[0].strip()
            if not config_part:
                # 예: "   # comment" 처럼 앞에 설정이 없는 경우
                continue

            lower_config = config_part.lower()
            tokens = token_split_pattern.split(lower_config)

            # SNMP community 관련 설정이 아닌 줄은 스킵
            if not any(k in tokens for k in community_keywords):
                continue

            # 실제 community 설정에서 public/private 사용 여부 확인
            if "public" in tokens or "private" in tokens:
                weak_entries.append({
                    "file": conf_path,
                    "line_no": idx,
                    "line": stripped  # 보고서에는 원문 라인 그대로 남김
                })

    if read_errors:
        content_lines.append("  - 일부 SNMP 설정파일은 읽는 데 실패함 (권한/인코딩 등 이슈 가능):")
        for path, err in read_errors[:10]:
            content_lines.append(f"      * {path} (오류: {err})")
        if len(read_errors) > 10:
            content_lines.append(f"      * ... (총 {len(read_errors)}개 파일에서 오류 발생)")
        content_lines.append("")

    # =====================================================
    # 4. 최종 판단
    # =====================================================
    content_lines.append("3) 최종 판단")

    if weak_entries:
        # 기본 community string(public/private)을 사용하는 경우 → 취약
        content_lines.append("  [판단]")
        content_lines.append("  - 다음 설정에서 기본 Community String(public/private) 사용이 확인됨:")
        for entry in weak_entries[:30]:
            content_lines.append(
                f"      * 파일: {entry['file']}, 라인: {entry['line_no']}, 내용: {entry['line']}"
            )
        if len(weak_entries) > 30:
            content_lines.append(f"      * ... (총 {len(weak_entries)}개 항목에서 기본 커뮤니티명 사용 발견)")
        content_lines.append("")
        content_lines.append("  - 권장값 : SNMP Community String은 public/private 등 기본값이 아닌,")
        content_lines.append("             추측이 어려운 임의의 복잡한 문자열을 사용해야 함.")
        content_lines.append("  - 현재값 : 위에 나열된 설정에서 public/private 기본 커뮤니티명이 사용되고 있어,")
        content_lines.append("             SNMP를 통한 정보 유출 및 설정 변경 공격에 노출될 수 있는 상태임.")
        content_lines.append("")
        content_lines.append("  - 조치예시 :")
        content_lines.append("      · /etc/snmp/snmpd.conf 등에서 public/private 대신 복잡한 문자열로 community를 재설정")
        content_lines.append("        예) com2sec notConfigUser default <복잡한_임의_문자열>")
        content_lines.append("      · 설정 변경 후 snmpd 서비스 재시작")
        content_lines.append("        예) systemctl restart snmpd")
        result_status = "취약"
        content_lines.append(f"[최종 판단] {result_status}")
    else:
        # 기본 community string 사용 흔적 없음 → 양호
        content_lines.append("  [판단]")
        content_lines.append("  - 점검 대상 SNMP 설정파일에서 'public', 'private'을 Community String으로 사용하는")
        content_lines.append("    활성 설정 라인을 발견하지 못함.")
        content_lines.append("")
        content_lines.append("  - 권장값 : SNMP 사용 시에는 복잡한 커뮤니티명을 사용하고,")
        content_lines.append("             접근 제어(ACL) 및 관리망 분리 등 추가 보안 통제를 적용해야 함.")
        content_lines.append("  - 현재값 : 기본 커뮤니티명(public/private)을 사용하지 않는 것으로 확인되어 '양호'로 판단함.")
        result_status = "양호"
        content_lines.append(f"[최종 판단] {result_status}")

    content = "\n".join(content_lines)

    # 엑셀 연동 시 사용
    add_result_from_title(name, result_status, content_lines)

    return name, content



























# ---------------------------------------------------------
# U-68 ~ U-72 점검 함수
# ---------------------------------------------------------

def check_u68_login_warning_banner():
    """
    [U-68] 로그온 시 경고 메시지 제공
    
    - /etc/motd, /etc/issue.net 등 배너 파일의 내용 확인
    - FTP 배너: /etc/vsftpd.conf의 ftpd_banner 설정 확인
    - 배너 메시지가 하나 이상 설정되어 있으면 '양호'
    - 모두 비어있거나 없으면 '취약'
    """
    title = "[U-68] 로그온 시 경고 메시지 제공"
    content = []
    
    print("  → [U-68] 로그온 시 경고 메시지 제공 중...")
    
    # -------------------------------------------------
    # 0) 설명 블록
    # -------------------------------------------------
    content.append("[U-68] 로그온 시 경고 메시지 제공")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 서버 및 주요 네트워크 서비스(Telnet, FTP, SMTP, DNS 등)에 로그인 배너가 설정되어 있는지 확인")
    content.append("점검목적 : 불필요한 시스템 정보를 비인가자에게 노출하지 않고, 불법적 사용에 대한 경고 문구 제공")
    content.append("보안위협 : 배너 미설정 시 OS 정보, 버전 정보가 노출될 수 있으며 공격자가 취약점 공격을 시도할 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : /etc/motd 또는 /etc/issue.net 등에 경고 메시지가 설정되어 있는 경우")
    content.append("  - 취약 : 경고 메시지가 존재하지 않거나 파일이 비어 있는 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) /etc/motd 파일 내용 확인")
    content.append("  2) /etc/issue.net (Telnet/SSH 배너 파일) 확인")
    content.append("  3) FTP 배너: /etc/vsftpd.conf 내 ftpd_banner 설정 확인")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) 배너 파일 존재 여부 및 내용 확인")
    content.append("")
    
    # ---------
    # 실제 점검
    # ---------
    overall_status = "양호"
    current_value_desc = ""
    
    banner_files = {
        "/etc/motd": None,
        "/etc/issue.net": None,
    }
    
    found_banner = False
    detail_findings = []
    
    # 1) /etc/motd
    if os.path.exists("/etc/motd"):
        try:
            motd_content = read_file("/etc/motd")
            banner_files["/etc/motd"] = motd_content
            if any(line.strip() for line in motd_content):
                found_banner = True
                detail_findings.append("   - /etc/motd: 내용 존재 (경고 메시지로 사용 가능)")
            else:
                detail_findings.append("   - /etc/motd: 파일은 있으나 내용 없음 (배너 미설정)")
        except Exception as e:
            detail_findings.append(f"   - /etc/motd: 읽기 오류 - {e}")
    else:
        detail_findings.append("   - /etc/motd: 파일 없음")
    
    # 2) /etc/issue.net
    if os.path.exists("/etc/issue.net"):
        try:
            issue_content = read_file("/etc/issue.net")
            banner_files["/etc/issue.net"] = issue_content
            if any(line.strip() for line in issue_content):
                found_banner = True
                detail_findings.append("   - /etc/issue.net: 내용 존재 (SSH/Telnet 경고 메시지 설정됨)")
            else:
                detail_findings.append("   - /etc/issue.net: 파일 있으나 내용 없음")
        except Exception as e:
            detail_findings.append(f"   - /etc/issue.net: 읽기 오류 - {e}")
    else:
        detail_findings.append("   - /etc/issue.net: 파일 없음")
    
    # 3) FTP 배너
    ftp_banner = None
    if os.path.exists("/etc/vsftpd.conf"):
        try:
            lines = read_file("/etc/vsftpd.conf")
            for line in lines:
                if line.strip().startswith("ftpd_banner"):
                    ftp_banner = line.strip()
                    if '"' in line:
                        msg = line.split('"')[1].strip()
                        if msg:
                            found_banner = True
                            detail_findings.append(f"   - FTP 배너 설정됨: {msg}")
                    else:
                        detail_findings.append("   - FTP ftpd_banner 설정 존재하지만 메시지 비어 있음")
        except Exception as e:
            detail_findings.append(f"   - FTP 설정파일 읽기 오류: {e}")
    else:
        detail_findings.append("   - FTP 설정파일 없음 (/etc/vsftpd.conf)")
    
    # ---------
    # 판정
    # ---------
    content.append("   [점검 결과]")
    for finding in detail_findings:
        content.append(finding)
    
    content.append("")
    content.append("   [판단]")
    
    if found_banner:
        overall_status = "양호"
        current_value_desc = "하나 이상의 배너 파일에서 경고 메시지가 확인됨"
        content.append("   - 하나 이상의 배너 파일에서 경고 메시지가 확인됨")
        content.append("   - 따라서 로그온 시 경고 메시지가 적절히 제공되는 것으로 판단됨")
    else:
        overall_status = "취약"
        current_value_desc = "motd / issue.net / FTP 배너 모두 내용이 없거나 파일 없음"
        content.append("   - motd / issue.net / FTP 배너 모두 내용이 없거나 파일 없음")
        content.append("   - 경고 메시지가 설정되어 있지 않으므로 시스템 정보 노출 위험이 있음")
        content.append("   - 경고 메시지를 설정하여 시스템 정보 노출을 최소화할 것을 권장함")
    
    content.append("")
    content.append("⇒ 권장값 : 경고 배너 설정 (/etc/motd 또는 /etc/issue.net에 적절한 경고 메시지 작성)")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    # -------------------------------------------------
    # 엑셀용 결과 저장
    # -------------------------------------------------
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)


def check_u69_nfs_access_file():
    """
    [U-69] NFS 설정파일 접근권한
    """
    title = "[U-69] NFS 설정파일 접근권한"
    content = []
    
    print("  → [U-69] NFS 설정파일 접근권한 중...")
    
    content.append("[U-69] NFS 설정파일 접근권한")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : NFS 접근제어 설정파일(/etc/exports 또는 /etc/dfs/dfstab)의 소유자 및 권한 점검")
    content.append("점검목적 : 비인가자의 설정파일 변조를 방지하여 불법적인 외부 마운트 차단")
    content.append("보안위협 : 접근제어 파일이 취약할 경우 공격자가 무단 마운트 설정을 추가하여 파일 변조 가능")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : NFS 설정파일의 소유자가 root이고 권한이 644 이하")
    content.append("  - 취약 : 소유자가 root가 아니거나, 권한이 644 이하가 아님")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) NFS 설정파일 존재 여부 확인 (/etc/exports, /etc/dfs/dfstab)")
    content.append("  2) 파일 소유자 및 권한 확인 (root, 644 이하 여부)")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) NFS 관련 설정파일 확인")
    content.append("")
    
    paths = ["/etc/exports", "/etc/dfs/dfstab"]
    existing_path = None
    
    for p in paths:
        if os.path.exists(p):
            existing_path = p
            break
    
    overall_status = "양호"
    current_value_desc = ""
    
    if not existing_path:
        content.append("   [점검 결과]")
        content.append("   - NFS 설정파일(/etc/exports, /etc/dfs/dfstab)이 존재하지 않음")
        content.append("   - NFS 서비스를 사용하지 않는 것으로 판단 → 보안상 문제 없음")
        content.append("")
        content.append("   [판단]")
        content.append("   - NFS 설정파일이 존재하지 않아 NFS 서비스 미사용 상태로 보안상 안전함")
        overall_status = "양호"
        current_value_desc = "NFS 설정파일이 존재하지 않음 (NFS 서비스 미사용)"
    else:
        content.append("   [점검 결과]")
        content.append(f"   - NFS 설정파일 발견: {existing_path}")
        
        try:
            st = os.stat(existing_path)
            mode = st.st_mode & 0o777
            uid = st.st_uid
            owner = pwd.getpwuid(uid).pw_name
            
            perm_str = stat.filemode(st.st_mode)
            content.append(f"   - 소유자: {owner} (UID={uid})")
            content.append(f"   - 권한 : {perm_str} ({mode:04o})")
            content.append("")
            
            owner_ok = (owner == "root")
            perm_ok = (mode <= 0o644)
            
            content.append("   [판단]")
            
            if owner_ok and perm_ok:
                overall_status = "양호"
                current_value_desc = "NFS 설정파일 소유자 및 권한이 적절함 (root, 644 이하)"
                content.append("   - [✓] 양호: NFS 설정파일 소유자 및 권한이 적절함 (root, 644 이하)")
            else:
                overall_status = "취약"
                reason = []
                if not owner_ok:
                    reason.append("소유자가 root가 아님")
                if not perm_ok:
                    reason.append("권한이 644 이하가 아님")
                reason_str = ", ".join(reason)
                
                current_value_desc = f"NFS 설정파일 보호 기준 미충족: {reason_str}"
                content.append(f"   - [!] 취약: {reason_str}")
                content.append(f"   - 조치: chown root {existing_path} && chmod 644 {existing_path}")
        
        except Exception as e:
            overall_status = "점검 실패"
            current_value_desc = f"설정파일 점검 중 오류 발생: {e}"
            content.append(f"   [오류]")
            content.append(f"   - [!] 오류 발생: {e}")
    
    content.append("")
    content.append("⇒ 권장값 : root 소유, chmod 644 권한")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)


def check_u70_smtp_expn_vrfy():
    """
    [U-70] expn, vrfy 명령어 제한
    """
    title = "[U-70] expn, vrfy 명령어 제한"
    content = []
    
    print("  → [U-70] expn, vrfy 명령어 제한 중...")
    
    content.append("[U-70] expn, vrfy 명령어 제한")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : SMTP 서비스 사용 시 VRFY, EXPN 명령어(noexpn, novrfy 옵션) 제한 설정 여부 점검")
    content.append("점검목적 : SMTP expn/vrfy 명령을 통한 계정 정보 및 사용자 정보 유출 방지")
    content.append("보안위협 : VRFY/EXPN을 통해 사용자 계정 존재 여부 및 메일링 리스트 정보가 노출될 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : SMTP 서비스 미사용 또는, sendmail 설정에 noexpn/novrfy/goaway 옵션이 설정된 경우")
    content.append("  - 취약 : SMTP 서비스를 사용하면서 noexpn/novrfy/goaway 옵션이 설정되어 있지 않은 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) sendmail 프로세스 동작 여부 확인")
    content.append("  2) 설정 파일(/etc/mail/sendmail.cf 또는 /etc/sendmail.cf) 존재 여부 확인")
    content.append("  3) PrivacyOptions 라인에 noexpn, novrfy, goaway 중 하나 이상 포함 여부 확인")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) SMTP(sendmail) 서비스 상태 확인")
    content.append("")
    
    overall_status = "양호"
    current_value_desc = ""
    
    sendmail_running = False
    sendmail_ps_output = ""
    
    try:
        ps_out = subprocess.check_output(
            ["ps", "-ef"],
            text=True,
            stderr=subprocess.DEVNULL
        )
        lines = ps_out.splitlines()
        for line in lines:
            if "sendmail" in line and "grep" not in line:
                sendmail_running = True
                sendmail_ps_output += line + "\n"
    except Exception as e:
        content.append(f"   [오류] ps 실행 중 오류 발생: {e}")
    
    content.append("   [점검 결과]")
    
    if sendmail_running:
        content.append("   - sendmail 프로세스가 동작 중인 것으로 보임:")
        for line in sendmail_ps_output.strip().split("\n"):
            content.append(f"     {line}")
    else:
        content.append("   - sendmail 프로세스 동작 없음 (SMTP 미사용 또는 다른 MTA 사용 가능성)")
    
    SENDMAIL_CANDIDATES = [
        "/etc/mail/sendmail.cf",
        "/etc/sendmail.cf"
    ]
    
    config_path = None
    for path in SENDMAIL_CANDIDATES:
        if os.path.exists(path):
            config_path = path
            break
    
    if config_path:
        content.append(f"   - sendmail 설정파일 발견: {config_path}")
    else:
        content.append("   - /etc/mail/sendmail.cf 및 /etc/sendmail.cf 설정파일이 존재하지 않음")
    
    privacy_line = None
    has_noexpn = False
    has_novrfy = False
    has_goaway = False
    
    if config_path:
        try:
            lines = read_file(config_path)
            for line in lines:
                if "PrivacyOptions" in line:
                    privacy_line = line.strip()
                    lower = privacy_line.lower()
                    if "noexpn" in lower:
                        has_noexpn = True
                    if "novrfy" in lower:
                        has_novrfy = True
                    if "goaway" in lower:
                        has_goaway = True
                    break
            
            if privacy_line:
                content.append(f"   - PrivacyOptions 설정 라인: {privacy_line}")
                content.append(f"     · noexpn 포함 여부: {has_noexpn}")
                content.append(f"     · novrfy 포함 여부: {has_novrfy}")
                content.append(f"     · goaway 포함 여부: {has_goaway}")
            else:
                content.append("   - PrivacyOptions 설정 라인을 찾지 못함 (기본값 또는 다른 위치에서 설정 가능성)")
        except Exception as e:
            content.append(f"   - 설정파일 읽기 오류: {e}")
    else:
        content.append("   - 설정파일이 없어 PrivacyOptions 설정 여부를 직접 확인할 수 없음")
    
    content.append("")
    content.append("   [판단]")
    
    if not sendmail_running and not config_path:
        overall_status = "양호"
        current_value_desc = "SMTP(sendmail) 서비스가 동작하지 않음 (미사용 상태)"
        content.append("   - [✓] 양호: SMTP(sendmail) 서비스를 사용하지 않는 것으로 판단됨.")
        content.append("     (sendmail 프로세스 및 설정파일 모두 없음)")
    elif config_path and (has_noexpn or has_novrfy or has_goaway):
        overall_status = "양호"
        current_value_desc = "sendmail 설정파일의 PrivacyOptions에 noexpn/novrfy/goaway 중 하나 이상이 설정됨"
        content.append("   - [✓] 양호: PrivacyOptions에 noexpn/novrfy/goaway 옵션이 설정되어 있음.")
    elif sendmail_running and config_path and not (has_noexpn or has_novrfy or has_goaway):
        overall_status = "취약"
        current_value_desc = "sendmail이 동작 중이며 설정파일은 존재하지만 PrivacyOptions에 noexpn/novrfy/goaway 옵션이 없음"
        content.append("   - [!] 취약: SMTP 서비스를 사용하지만 noexpn/novrfy/goaway 옵션이 설정되어 있지 않음.")
        content.append("   - 조치: /etc/mail/sendmail.cf 또는 /etc/sendmail.cf의 PrivacyOptions 설정에")
        content.append("     noexpn, novrfy 또는 goaway 추가 필요.")
    elif sendmail_running and not config_path:
        overall_status = "점검필요"
        current_value_desc = "sendmail 프로세스는 있으나 설정파일을 찾지 못함"
        content.append("   - [※] 점검 필요: sendmail 프로세스는 있으나 설정파일을 찾지 못했음.")
        content.append("   - 조치: 실제 sendmail 설정 경로 확인 후 PrivacyOptions에")
        content.append("     noexpn/novrfy/goaway 설정 여부 점검 필요.")
    else:
        overall_status = "양호"
        current_value_desc = "sendmail 설정파일은 존재하지만 현재 프로세스는 동작하지 않음"
        content.append("   - [✓] 양호: sendmail 데몬이 실행 중이지 않음(서비스 미사용 상태로 판단).")
    
    content.append("")
    content.append("⇒ 권장값 : SMTP 미사용 또는 PrivacyOptions에 noexpn/novrfy/goaway 옵션 설정")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)


def check_u71_apache_info_hide():
    """
    [U-71] Apache 웹 서비스 정보 숨김
    """
    title = "[U-71] Apache 웹 서비스 정보 숨김"
    content = []
    
    print("  → [U-71] Apache 웹 서비스 정보 숨김 중...")
    
    content.append("[U-71] Apache 웹 서비스 정보 숨김")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : Apache 웹 서버에서 ServerTokens 및 ServerSignature 설정 여부 확인")
    content.append("점검목적 : 웹 서버 버전, OS 등 민감한 정보 노출 방지")
    content.append("보안위협 : 노출된 정보는 공격자가 취약점을 탐색하는 데 사용될 수 있음")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : ServerTokens Prod, ServerSignature Off 로 설정된 경우")
    content.append("  - 취약 : 두 지시자가 설정되지 않았거나 값이 올바르지 않은 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) Apache2 실행 여부 확인")
    content.append("  2) Ubuntu: /etc/apache2/conf-available/security.conf 확인")
    content.append("  3) RHEL/CentOS: /etc/httpd/conf/httpd.conf 또는 conf.d/*.conf 확인")
    content.append("  4) ServerTokens / ServerSignature 설정 존재 여부 및 값 판단")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) Apache 실행 상태 및 설정 확인")
    content.append("")
    
    overall_status = "양호"
    current_value_desc = ""
    
    apache_running = False
    try:
        ps_out = subprocess.check_output(["ps", "-ef"], text=True, stderr=subprocess.DEVNULL)
        if "apache2" in ps_out or "httpd" in ps_out:
            apache_running = True
            content.append("   - Apache 프로세스 동작 중")
        else:
            content.append("   - Apache 프로세스가 보이지 않음 (웹 서비스 미사용일 가능성)")
    except:
        content.append("   - Apache 프로세스 확인 실패")
    
    CONFIG_CANDIDATES = [
        "/etc/apache2/conf-available/security.conf",
        "/etc/apache2/apache2.conf",
        "/etc/httpd/conf/httpd.conf",
        "/etc/httpd/conf.modules.d/00-base.conf",
        "/etc/httpd/conf.d/security.conf"
    ]
    
    config_files_found = [f for f in CONFIG_CANDIDATES if os.path.exists(f)]
    
    if config_files_found:
        content.append("   - 확인된 Apache 설정 파일:")
        for cf in config_files_found:
            content.append(f"     · {cf}")
    else:
        content.append("   - Apache 설정 파일을 찾을 수 없음 → Apache 미설치 가능성")
        overall_status = "양호"
        current_value_desc = "Apache 서비스를 사용하지 않는 것으로 판단됨"
        
        content.append("")
        content.append("   [판단]")
        content.append("   - [✓] 양호: Apache 웹 서버를 사용하지 않으므로 정보 노출 위험 없음.")
        
        add_result_from_title(
            title=title,
            overall_status=overall_status,
            content_lines=content,
        )
        
        return title, "\n".join(content)
    
    server_tokens_ok = False
    server_signature_ok = False
    
    for path in config_files_found:
        try:
            lines = read_file(path)
            for line in lines:
                clean = line.strip().lower()
                if clean.startswith("servertokens"):
                    if "prod" in clean:
                        server_tokens_ok = True
                if clean.startswith("serversignature"):
                    if "off" in clean:
                        server_signature_ok = True
        except Exception as e:
            content.append(f"   - 파일 읽기 오류 ({path}): {e}")
    
    content.append("")
    content.append("   [설정 값 확인]")
    content.append(f"   - ServerTokens 설정: {'적절 (Prod)' if server_tokens_ok else '부적절 또는 미설정'}")
    content.append(f"   - ServerSignature 설정: {'적절 (Off)' if server_signature_ok else '부적절 또는 미설정'}")
    content.append("")
    content.append("   [판단]")
    
    if not apache_running:
        overall_status = "양호"
        current_value_desc = "Apache 비활성화 상태 (정보 노출 없음)"
        content.append("   - [✓] 양호 : Apache 비활성화 상태 (정보 노출 없음).")
    elif server_tokens_ok and server_signature_ok:
        overall_status = "양호"
        current_value_desc = "ServerTokens Prod + ServerSignature Off 로 설정됨"
        content.append("   - [✓] 양호 : 정보 노출 방지 설정이 적용됨.")
    else:
        overall_status = "취약"
        current_value_desc = "웹 서버 정보 숨김 설정(ServerTokens Prod / ServerSignature Off)이 적용되지 않음"
        content.append("   - [!] 취약 : 설정 부족으로 Apache 버전 정보 노출 우려.")
        content.append("   - 조치: Apache 설정 파일에 다음 항목 추가 및 재시작 필요:")
        content.append("     · ServerTokens Prod")
        content.append("     · ServerSignature Off")
    
    content.append("")
    content.append("⇒ 권장값 : ServerTokens Prod, ServerSignature Off")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)


def check_u72_logging_policy():
    """
    [U-72] 정책에 따른 시스템 로깅 설정
    """
    title = "[U-72] 정책에 따른 시스템 로깅 설정"
    content = []
    
    print("  → [U-72] 정책에 따른 시스템 로깅 설정 중...")

    content.append('''================================================''')
    content.append("[U-72] 정책에 따른 시스템 로깅 설정")
    content.append("")
    content.append("<점검사항>")
    content.append("점검내용 : 정책에 따른 시스템 로깅 설정 적용 여부")
    content.append("점검목적 : 보안 사고 발생 시 원인 규명 및 증적 확보")
    content.append("보안위협 : 로그 미기록 시 법적 대응 및 사고 분석 불가능")
    content.append("참고 : Ubuntu 24.04는 /etc/syslog.conf가 없고 rsyslog/journald 방식 사용")
    content.append("")
    content.append("<점검 방식>")
    content.append("판단기준 :")
    content.append("  - 양호 : rsyslog/journald 정책이 정상 구성되어 로그가 기록되는 경우")
    content.append("  - 취약 : 정책이 없거나 주석/비활성으로 로그가 제대로 남지 않는 경우")
    content.append("")
    content.append("점검 절차 :")
    content.append("  1) rsyslog.conf 존재 여부 확인")
    content.append("  2) 주요 로그 규칙 존재 여부 확인 (*.info, authpriv.*, mail.*, cron.* 등)")
    content.append("  3) journald.conf에서 Storage 옵션 확인")
    content.append("  4) /var/log 디렉터리 내 실제 로그 파일 존재 확인")
    content.append("")
    
    content.append("<판단근거>")
    content.append("1) 시스템 로깅 정책 설정 확인")
    content.append("")
    
    overall_status = "양호"
    current_value_desc = ""
    
    rsyslog_conf = "/etc/rsyslog.conf"
    rsyslog_exists = os.path.exists(rsyslog_conf)
    
    if rsyslog_exists:
        content.append(f"   - rsyslog 설정 파일 존재: {rsyslog_conf}")
        try:
            rsyslog_lines = read_file(rsyslog_conf)
        except Exception as e:
            content.append(f"   - rsyslog.conf 읽기 오류: {e}")
            rsyslog_lines = []
    else:
        content.append("   - [!] rsyslog.conf 없음 → journald-only 환경 또는 비정상 구성 가능")
        rsyslog_lines = []
    
    required_rules = [
        "*.info",
        "authpriv.*",
        "cron.*",
        "mail.*",
    ]
    
    rule_found = {rule: False for rule in required_rules}
    
    for line in rsyslog_lines:
        L = line.strip()
        if not L or L.startswith("#"):
            continue
        for rule in required_rules:
            if rule in L:
                rule_found[rule] = True
    
    content.append("")
    content.append("   [rsyslog 주요 규칙 확인]")
    
    for rule, found in rule_found.items():
        status = "O(존재)" if found else "X(미존재)"
        content.append(f"   - {rule} : {status}")
    
    journald_conf = "/etc/systemd/journald.conf"
    journald_exists = os.path.exists(journald_conf)
    
    journald_persistent = False
    
    if journald_exists:
        try:
            j_lines = read_file(journald_conf)
            for line in j_lines:
                clean = line.strip().lower()
                if clean.startswith("storage"):
                    if "persistent" in clean:
                        journald_persistent = True
            
            content.append("")
            content.append("   [journald 설정 확인]")
            content.append(f"   - journald.conf 존재: {journald_conf}")
            status = "O(영구 기록)" if journald_persistent else "X(비영구 또는 기본값)"
            content.append(f"   - Storage=persistent 여부: {status}")
        except Exception as e:
            content.append(f"   - journald.conf 읽기 오류: {e}")
    else:
        content.append("")
        content.append("   [journald 설정 확인]")
        content.append("   - journald.conf 없음 (기본값으로 동작)")
    
    varlog = "/var/log"
    logs_exist = False
    log_count = 0
    
    if os.path.exists(varlog):
        try:
            log_count = len(os.listdir(varlog))
            logs_exist = log_count > 10
        except:
            pass
    
    content.append("")
    content.append("   [/var/log 로그 파일 상태]")
    status = "O(로그 파일 존재)" if logs_exist else "X(로그 미생성 또는 장애)"
    content.append(f"   - /var/log/* 존재 여부: {status} ({log_count} 항목)")
    
    content.append("")
    content.append("   [판단]")
    
    enough_rules = any(rule_found.values())
    
    if enough_rules and logs_exist:
        overall_status = "양호"
        current_value_desc = "로그 정책이 정상 작동 중이며 시스템 로그가 생성되고 있음"
        content.append("   - [✓] 양호 : 시스템 로깅 정책 정상 동작")
        content.append("   - rsyslog 규칙이 설정되어 있고 /var/log에 로그 파일이 생성되고 있음")
    else:
        overall_status = "취약"
        current_value_desc = "로그 정책이 설정되지 않았거나 로그 파일이 정상 생성되지 않음"
        content.append("   - [!] 취약 : 로그 정책 미적용 또는 로그 파일 부족")
        content.append("   - 조치: rsyslog.conf에 필수 로그 규칙 설정 및 journald 활성화 필요")
    
    content.append("")
    content.append("⇒ 권장값 : 조직 정책에 맞게 rsyslog.conf 및 journald.conf 설정")
    content.append(f"   현재값 : {current_value_desc}")
    content.append("")
    content.append(f"[최종 판단] {overall_status}")
    
    add_result_from_title(
        title=title,
        overall_status=overall_status,
        content_lines=content,
    )
    save_result(title, "\n".join(content))
    
    return title, "\n".join(content)


# ---------------------------------------------------------
# 메인 진입점
# ---------------------------------------------------------

def main():
    # U-01 ~ U-12 점검 호출 (기본 보안 설정)
    try:
        name_u01, content_u01 = check_u01_root_remote()
        save_result(name_u01, content_u01)
    except Exception as e:
        print(f"경고: U-01 점검 실행 중 오류 발생 - {e}")

    try:
        name_u02, content_u02 = check_u02_password_complexity()
        save_result(name_u02, content_u02)
    except Exception as e:
        print(f"경고: U-02 점검 실행 중 오류 발생 - {e}")

    try:
        name_u03, content_u03 = check_u03_set_account_lock_thresholds()
        save_result(name_u03, content_u03)
    except Exception as e:
        print(f"경고: U-03 점검 실행 중 오류 발생 - {e}")

    try:
        name_u04, content_u04 = check_u04_password_file_protection()
        save_result(name_u04, content_u04)
    except Exception as e:
        print(f"경고: U-04 점검 실행 중 오류 발생 - {e}")

    try:
        name_u05, content_u05 = check_u05_root_path_has_dot_improved()
        save_result(name_u05, content_u05)
    except Exception as e:
        print(f"경고: U-05 점검 실행 중 오류 발생 - {e}")

    try:
        name_u06, content_u06 = check_u06_file_directory_owner()
        save_result(name_u06, content_u06)
    except Exception as e:
        print(f"경고: U-06 점검 실행 중 오류 발생 - {e}")

    try:
        name_u07, content_u07 = check_u07_passwd_owner_permission()
        save_result(name_u07, content_u07)
    except Exception as e:
        print(f"경고: U-07 점검 실행 중 오류 발생 - {e}")

    try:
        name_u08, content_u08 = check_u08_shadow_owner_permission()
        save_result(name_u08, content_u08)
    except Exception as e:
        print(f"경고: U-08 점검 실행 중 오류 발생 - {e}")

    try:
        name_u09, content_u09 = check_u09_host_owner_permission()
        save_result(name_u09, content_u09)
    except Exception as e:
        print(f"경고: U-09 점검 실행 중 오류 발생 - {e}")

    try:
        name_u10, content_u10 = check_u10_inetd_and_systemd_units()
        save_result(name_u10, content_u10)
    except Exception as e:
        print(f"경고: U-10 점검 실행 중 오류 발생 - {e}")

    try:
        name_u11, content_u11 = check_u11_syslog_owner_permission()
        save_result(name_u11, content_u11)
    except Exception as e:
        print(f"경고: U-11 점검 실행 중 오류 발생 - {e}")

    try:
        name_u12, content_u12 = check_u12_services_owner_permission()
        save_result(name_u12, content_u12)
    except Exception as e:
        print(f"경고: U-12 점검 실행 중 오류 발생 - {e}")

    # U-13~27 점검 호출 (추가 보안 설정)
    try:
        name_u13, content_u13 = check_u13_unnecessary_suid_sgid()
        save_result(name_u13, content_u13)
    except Exception as e:
        print(f"경고: U-13 점검 실행 중 오류 발생 - {e}")

    try:
        name_u14, content_u14 = check_u14_home_directory_env_files()
        save_result(name_u14, content_u14)
    except Exception as e:
        print(f"경고: U-14 점검 실행 중 오류 발생 - {e}")

    try:
        name_u15, content_u15 = check_u15_world_writable_files()
        save_result(name_u15, content_u15)
    except Exception as e:
        print(f"경고: U-15 점검 실행 중 오류 발생 - {e}")

    try:
        name_u16, content_u16 = check_u16_invalid_device_files()
        save_result(name_u16, content_u16)
    except Exception as e:
        print(f"경고: U-16 점검 실행 중 오류 발생 - {e}")

    try:
        name_u17, content_u17 = check_u17_rhosts_usage()
        save_result(name_u17, content_u17)
    except Exception as e:
        print(f"경고: U-17 점검 실행 중 오류 발생 - {e}")

    try:
        name_u18, content_u18 = check_u18_tcp_wrapper()
        save_result(name_u18, content_u18)
    except Exception as e:
        print(f"경고: U-18 점검 실행 중 오류 발생 - {e}")

    try:
        name_u19, content_u19 = check_u19_finger_service()
        save_result(name_u19, content_u19)
    except Exception as e:
        print(f"경고: U-19 점검 실행 중 오류 발생 - {e}")

    try:
        name_u20, content_u20 = check_u20_anonymous_ftp()
        save_result(name_u20, content_u20)
    except Exception as e:
        print(f"경고: U-20 점검 실행 중 오류 발생 - {e}")

    try:
        name_u21, content_u21 = check_u21_r_service()
        save_result(name_u21, content_u21)
    except Exception as e:
        print(f"경고: U-21 점검 실행 중 오류 발생 - {e}")

    try:
        name_u22, content_u22 = check_u22_crond_permission()
        save_result(name_u22, content_u22)
    except Exception as e:
        print(f"경고: U-22 점검 실행 중 오류 발생 - {e}")

    try:
        name_u23, content_u23 = check_u23_dos_vulnerable_services()
        save_result(name_u23, content_u23)
    except Exception as e:
        print(f"경고: U-23 점검 실행 중 오류 발생 - {e}")

    try:
        name_u24, content_u24 = check_u24_nfs_service()
        save_result(name_u24, content_u24)
    except Exception as e:
        print(f"경고: U-24 점검 실행 중 오류 발생 - {e}")

    try:
        name_u25, content_u25 = check_u25_nfs_access_control()
        save_result(name_u25, content_u25)
    except Exception as e:
        print(f"경고: U-25 점검 실행 중 오류 발생 - {e}")

    try:
        name_u26, content_u26 = check_u26_automountd_service()
        save_result(name_u26, content_u26)
    except Exception as e:
        print(f"경고: U-26 점검 실행 중 오류 발생 - {e}")

    try:
        name_u27, content_u27 = check_u27_rpc_service()
        save_result(name_u27, content_u27)
    except Exception as e:
        print(f"경고: U-27 점검 실행 중 오류 발생 - {e}")

    # U-28 점검
    name_u28, content_u28 = check_u28_nis_service()
    save_result(name_u28, content_u28)
    # U-29 점검
    name_u29, content_u29 = check_u29_tftp_talk_service()
    save_result(name_u29, content_u29)
    # U-30 점검
    name_u30, content_u30 = check_u30_sendmail_version_usage()
    save_result(name_u30, content_u30)
    #  U-31 점검
    name_u31, content_u31 = check_u31_smtp_relay_restriction()
    save_result(name_u31, content_u31)
    #  U-32 점검
    name_u32, content_u32 = check_u32_sendmail_restrictqrun()
    save_result(name_u32, content_u32)
    






    # U-34 점검
    name_u34, content_u34 = check_u34_dns_zone_transfer()
    save_result(name_u34, content_u34)
    # U-35 점검
    name_u35, content_u35 = check_u35_apache_directory_indexes()
    save_result(name_u35, content_u35)
    # U-36 점검
    name_u36, content_u36 = check_u36_apache_run_user_group()
    save_result(name_u36, content_u36)
    # U-37 점검
    name_u37, content_u37 = check_u37_prevent_parent_directory_access()
    save_result(name_u37, content_u37)
    # U-38 점검
    name_u38, content_u38 = check_u38_apache_unnecessary_files()
    save_result(name_u38, content_u38)
    # U-39 점검
    name_u39, content_u39 = check_u39_apache_symlink_restriction()
    save_result(name_u39, content_u39)
    # U-40 점검
    name_u40, content_u40 = check_u40_apache_file_upload_download_limit()
    save_result(name_u40, content_u40)
    # U-41 점검
    name_u41, content_u41 = check_u41_apache_documentroot_separation()
    save_result(name_u41, content_u41)
    # U-42점검은 관리자와의 커피챗인데...

    # =========================================================
    # U-44 ~ U-57 점검 호출
    # 해당 함수들은 내부에서 이미 save_result를 호출하므로
    # 여기서는 함수만 실행하면 결과가 results에 추가됩니다.
    # =========================================================
    try:
        check_u44_abc()
    except Exception:
        print("경고: U-44 점검 실행 중 오류 발생")

    try:
        check_u45_abc()
    except Exception:
        print("경고: U-45 점검 실행 중 오류 발생")

    try:
        check_u46_abc()
    except Exception:
        print("경고: U-46 점검 실행 중 오류 발생")

    try:
        check_u47_abc()
    except Exception:
        print("경고: U-47 점검 실행 중 오류 발생")

    try:
        check_u48_abc()
    except Exception:
        print("경고: U-48 점검 실행 중 오류 발생")

    try:
        check_u49_abc()
    except Exception:
        print("경고: U-49 점검 실행 중 오류 발생")

    try:
        check_u50_abc()
    except Exception:
        print("경고: U-50 점검 실행 중 오류 발생")

    try:
        check_u51_abc()
    except Exception:
        print("경고: U-51 점검 실행 중 오류 발생")

    try:
        check_u52_abc()
    except Exception:
        print("경고: U-52 점검 실행 중 오류 발생")

    try:
        check_u53_abc()
    except Exception:
        print("경고: U-53 점검 실행 중 오류 발생")

    try:
        check_u54_abc()
    except Exception:
        print("경고: U-54 점검 실행 중 오류 발생")

    try:
        check_u55_abc()
    except Exception:
        print("경고: U-55 점검 실행 중 오류 발생")

    try:
        check_u56_abc()
    except Exception:
        print("경고: U-56 점검 실행 중 오류 발생")


    try:
        check_u57_abc()
    except Exception:
        print("경고: U-57 점검 실행 중 오류 발생")


    # U-58 ~ U-72 점검 호출
    try:
        name_u58, content_u58 = check_u58()
        save_result(name_u58, content_u58)
    except Exception as e:
        print(f"경고: U-58 점검 실행 중 오류 발생 - {e}")
    try:
        name_u59, content_u59 = check_u59()
        save_result(name_u59, content_u59)
    except Exception as e:
        print(f"경고: U-59 점검 실행 중 오류 발생 - {e}")
    try:
        name_u60, content_u60 = check_u60()
        save_result(name_u60, content_u60)
    except Exception as e:
        print(f"경고: U-60 점검 실행 중 오류 발생 - {e}")
    try:
        name_u61, content_u61 = check_u61()
        save_result(name_u61, content_u61)
    except Exception as e:
        print(f"경고: U-61 점검 실행 중 오류 발생 - {e}")
    try:
        name_u62, content_u62 = check_u62()
        save_result(name_u62, content_u62)
    except Exception as e:
        print(f"경고: U-62 점검 실행 중 오류 발생 - {e}")
    
    try:
        name_u63, content_u63 = check_u63_ftpusers_owner_permission()
        save_result(name_u63, content_u63)
    except Exception as e:
        print(f"경고: U-63 점검 실행 중 오류 발생 - {e}")

    try:
        name_u64, content_u64 = check_u64_ftp_root_access()
        save_result(name_u64, content_u64)
    except Exception as e:
        print(f"경고: U-64 점검 실행 중 오류 발생 - {e}")

    try:
        name_u65, content_u65 = check_u65_at_service_permission()
        save_result(name_u65, content_u65)
    except Exception as e:
        print(f"경고: U-65 점검 실행 중 오류 발생 - {e}")

    try:
        name_u66, content_u66 = check_u66_snmp_service_status()
        save_result(name_u66, content_u66)
    except Exception as e:
        print(f"경고: U-66 점검 실행 중 오류 발생 - {e}")

    try:
        name_u67, content_u67 = check_u67_snmp_community_string()
        save_result(name_u67, content_u67)
    except Exception as e:
        print(f"경고: U-67 점검 실행 중 오류 발생 - {e}")


    try:
        name_u68, content_u68 = check_u68_login_warning_banner()
        save_result(name_u68, content_u68)
    except Exception as e:
        print(f"경고: U-68 점검 실행 중 오류 발생 - {e}")

    try:
        name_u69, content_u69 = check_u69_nfs_access_file()
        save_result(name_u69, content_u69)
    except Exception as e:
        print(f"경고: U-69 점검 실행 중 오류 발생 - {e}")

    try:
        name_u70, content_u70 = check_u70_smtp_expn_vrfy()
        save_result(name_u70, content_u70)
    except Exception as e:
        print(f"경고: U-70 점검 실행 중 오류 발생 - {e}")

    try:
        name_u71, content_u71 = check_u71_apache_info_hide()
        save_result(name_u71, content_u71)
    except Exception as e:
        print(f"경고: U-71 점검 실행 중 오류 발생 - {e}")

    try:
        name_u72, content_u72 = check_u72_logging_policy()
        save_result(name_u72, content_u72)
    except Exception as e:
        print(f"경고: U-72 점검 실행 중 오류 발생 - {e}")

    

    # 결과 파일로 저장
    write_results_to_file()
    print(f"\n총 {len(results)}개 항목 점검 완료")

    # results에서 U-28~U-57 항목을 자동으로 reports에 변환
    report_descriptions = {
        "U-01": {
            "check_content": "root 계정 원격 접속 제한 점검",
            "purpose": "root 계정의 원격 접속을 차단하여 관리자 권한 탈취 위험 방지",
            "risk": "root 계정 원격 로그인 허용 시 무차별 대입 공격으로 시스템 완전 장악 가능",
            "criteria": "SSH 설정에서 PermitRootLogin이 no로 설정되어 있으면 양호"
        },
        "U-02": {
            "check_content": "패스워드 복잡성 설정 점검",
            "purpose": "복잡한 패스워드 정책을 통해 무차별 대입 공격 방어",
            "risk": "단순 패스워드 사용 시 쉽게 추측되어 계정 탈취 위험",
            "criteria": "영문/숫자/특수문자 조합, 최소 8자 이상 설정되면 양호"
        },
        "U-03": {
            "check_content": "계정 잠금 임계값 설정 점검",
            "purpose": "로그인 실패 횟수 제한으로 무차별 대입 공격 방어",
            "risk": "계정 잠금 미설정 시 무제한 로그인 시도 가능",
            "criteria": "로그인 실패 5회 이하로 계정 잠금 설정되면 양호"
        },
        "U-04": {
            "check_content": "패스워드 파일 보호 점검",
            "purpose": "/etc/shadow 파일을 사용하여 암호화된 패스워드 보호",
            "risk": "/etc/passwd에 패스워드 저장 시 해시 크랙으로 패스워드 유출 가능",
            "criteria": "/etc/shadow 사용하고 /etc/passwd에 x 표시되면 양호"
        },
        "U-05": {
            "check_content": "root 홈, 패스 디렉터리 권한 및 패스 설정 점검",
            "purpose": "root PATH에 현재 디렉터리(.)가 포함되지 않도록 하여 트로이목마 공격 방지",
            "risk": "PATH에 . 포함 시 악의적인 스크립트 실행 위험",
            "criteria": "PATH에 현재 디렉터리(.)가 맨 앞이나 중간에 없으면 양호"
        },
        "U-06": {
            "check_content": "파일 및 디렉터리 소유자 설정 점검",
            "purpose": "소유자 없는 파일을 제거하여 불필요한 보안 취약점 제거",
            "risk": "소유자 없는 파일은 공격자가 악용 가능",
            "criteria": "소유자 없는 파일이 없으면 양호"
        },
        "U-07": {
            "check_content": "/etc/passwd 파일 소유자 및 권한 설정 점검",
            "purpose": "패스워드 파일의 무단 수정 방지",
            "risk": "권한 설정 부적절 시 공격자가 계정 정보 변조 가능",
            "criteria": "소유자 root, 권한 644 이하면 양호"
        },
        "U-08": {
            "check_content": "/etc/shadow 파일 소유자 및 권한 설정 점검",
            "purpose": "암호화된 패스워드 파일 보호",
            "risk": "권한 설정 부적절 시 패스워드 해시 유출 및 크랙 가능",
            "criteria": "소유자 root, 권한 400 또는 000이면 양호"
        },
        "U-09": {
            "check_content": "/etc/hosts 파일 소유자 및 권한 설정 점검",
            "purpose": "호스트 파일 변조로 인한 DNS 스푸핑 공격 방지",
            "risk": "hosts 파일 변조 시 악성 사이트로 리다이렉트 가능",
            "criteria": "소유자 root, 권한 600 이하면 양호"
        },
        "U-10": {
            "check_content": "/etc/inetd.conf 파일 소유자 및 권한 설정 점검",
            "purpose": "인터넷 서비스 데몬 설정 파일 보호",
            "risk": "inetd.conf 변조 시 불필요한 서비스 활성화 가능",
            "criteria": "소유자 root, 권한 600 이하면 양호"
        },
        "U-11": {
            "check_content": "/etc/syslog.conf 파일 소유자 및 권한 설정 점검",
            "purpose": "로그 설정 파일 보호로 로그 위변조 방지",
            "risk": "syslog.conf 변조 시 로그 기록 누락 및 증거 인멸 가능",
            "criteria": "소유자 root 또는 bin, 권한 644 이하면 양호"
        },
        "U-12": {
            "check_content": "/etc/services 파일 소유자 및 권한 설정 점검",
            "purpose": "서비스 포트 정보 파일 보호",
            "risk": "services 파일 변조 시 서비스 포트 혼선 발생",
            "criteria": "소유자 root, 권한 644 이하면 양호"
        },
        "U-13": {
            "check_content": "SUID, SGID, Sticky bit 설정 파일 점검",
            "purpose": "불필요한 SUID/SGID 파일 제거로 권한 상승 공격 방지",
            "risk": "불필요한 SUID 파일 악용 시 root 권한 획득 가능",
            "criteria": "불필요한 SUID/SGID 파일이 없으면 양호"
        },
        "U-14": {
            "check_content": "사용자, 시스템 시작파일 및 환경파일 소유자 및 권한 설정 점검",
            "purpose": "환경 설정 파일 보호로 백도어 설치 방지",
            "risk": ".bashrc, .profile 등 변조 시 로그인 시 악성 코드 실행 가능",
            "criteria": "소유자가 본인이고 타인 쓰기 권한 없으면 양호"
        },
        "U-15": {
            "check_content": "world writable 파일 점검",
            "purpose": "모든 사용자가 쓰기 가능한 파일 제거로 데이터 무결성 보호",
            "risk": "world writable 파일은 누구나 변조 가능",
            "criteria": "world writable 파일이 없으면 양호"
        },
        "U-16": {
            "check_content": "/dev에 존재하지 않는 device 파일 점검",
            "purpose": "불필요한 디바이스 파일 제거로 백도어 차단",
            "risk": "비정상 device 파일은 백도어로 악용 가능",
            "criteria": "major, minor number 없는 device 파일이 없으면 양호"
        },
        "U-17": {
            "check_content": "$HOME/.rhosts, hosts.equiv 사용 금지",
            "purpose": "r-command 신뢰 관계 설정 파일 제거로 무인증 접속 차단",
            "risk": ".rhosts 파일 존재 시 패스워드 없이 원격 접속 가능",
            "criteria": ".rhosts, hosts.equiv 파일이 없으면 양호"
        },
        "U-18": {
            "check_content": "접속 IP 및 포트 제한 점검",
            "purpose": "TCP Wrapper를 통한 접근 제어로 불법 접속 차단",
            "risk": "접속 제한 미설정 시 무차별 접속 시도 가능",
            "criteria": "/etc/hosts.allow, hosts.deny 설정되어 있거나 iptables가 설정되어 있는 경우 양호"
        },
        "U-19": {
            "check_content": "finger 서비스 비활성화 여부 점검",
            "purpose": "finger를 통해 비인가자에게 사용자 정보가 조회되는 것을 차단",
            "risk": "비인가자에게 사용자 정보가 조회되어 패스워드 공격을 통한 시스템 권한 탈취",
            "criteria": "Finger 서비스가 비활성화 되어 있는 경우 양호"
        },
        "U-20": {
            "check_content": "익명 FTP 비활성화 점검",
            "purpose": "익명 FTP 접속 차단으로 정보 유출 방지",
            "risk": "익명 FTP 허용 시 누구나 파일 다운로드 가능",
            "criteria": "anonymous FTP 비활성화되어 있으면 양호"
        },
        "U-21": {
            "check_content": "r 계열 서비스 비활성화 점검",
            "purpose": "비암호화 r-command 서비스 제거로 스니핑 공격 방지",
            "risk": "rlogin, rsh 등은 평문 전송으로 패스워드 탈취 가능",
            "criteria": "rlogin, rsh, rexec 서비스가 비활성화되면 양호"
        },
        "U-22": {
            "check_content": "cron 파일 소유자 및 권한 설정 점검",
            "purpose": "cron 설정 파일 보호로 악의적인 예약 작업 등록 방지",
            "risk": "cron 파일 변조 시 악성 코드 정기 실행 가능",
            "criteria": "cron 관련 파일 소유자 root, 권한 640 이하면 양호"
        },
        "U-23": {
            "check_content": "DoS 공격에 취약한 서비스 비활성화 점검",
            "purpose": "echo, discard 등 DoS 공격에 악용 가능한 서비스 제거",
            "risk": "echo, discard 서비스 악용 시 시스템 자원 고갈",
            "criteria": "echo, discard, daytime, chargen 서비스 비활성화되면 양호"
        },
        "U-24": {
            "check_content": "NFS 서비스 비활성화 점검",
            "purpose": "불필요한 NFS 서비스 제거로 원격 마운트 공격 방지",
            "risk": "NFS 서비스 취약 시 파일 시스템 무단 마운트 가능",
            "criteria": "NFS 서비스가 비활성화되어 있으면 양호"
        },
        "U-25": {
            "check_content": "NFS 접근 통제 점검",
            "purpose": "NFS 공유 디렉터리 접근 제한으로 무단 마운트 방지",
            "risk": "everyone 공유 설정 시 누구나 마운트 가능",
            "criteria": "/etc/exports에 everyone 설정 없으면 양호"
        },
        "U-26": {
            "check_content": "automountd 제거 점검",
            "purpose": "자동 마운트 기능 제거로 불필요한 파일 시스템 노출 방지",
            "risk": "automountd 동작 시 공격자가 자동 마운트 악용 가능",
            "criteria": "automountd 데몬이 비활성화되어 있으면 양호"
        },
        "U-27": {
            "check_content": "RPC 서비스 점검",
            "purpose": "불필요한 RPC 서비스 제거로 원격 프로시저 공격 방지",
            "risk": "RPC 서비스 취약점 악용 시 원격 코드 실행 가능",
            "criteria": "불필요한 RPC 서비스가 비활성화되어 있으면 양호"
        },
        "U-28": {
            "check_content": "NIS(Network Information Service) 서비스 데몬 구동 여부 확인",
            "purpose": "보안상 취약한 NIS 서비스를 비활성화하여 계정/패스워드 정보 유출 위험 방지",
            "risk": "NIS 서비스 활성화 시 비인가자가 타시스템의 root 권한 획득 가능",
            "criteria": "NIS 관련 데몬(ypserv, ypbind 등)이 없으면 양호, 있으면 취약"
        },
        "U-29": {
            "check_content": "TFTP, TALK 서비스 비활성화 여부 확인",
            "purpose": "암호화되지 않은 원격 통신 서비스를 제거하여 데이터 도청 위험 방지",
            "risk": "TFTP/TALK 서비스 활성화 시 통신 내용이 평문으로 전송되어 정보 유출 가능",
            "criteria": "해당 서비스가 비활성화되면 양호, 활성화되면 취약"
        },
        "U-30": {
            "check_content": "Sendmail 버전 확인 및 사용 여부 점검",
            "purpose": "오래된 메일 서버의 알려진 보안 취약점을 줄이기 위함",
            "risk": "오래된 Sendmail 버전은 보안 취약점이 많아 악성 공격에 노출 가능",
            "criteria": "최신 버전이거나 필요 없으면 제거되어 있을 때 양호"
        },
        "U-31": {
            "check_content": "SMTP relay 기능 제한 설정 여부 확인",
            "purpose": "SMTP relay를 제한하여 메일 서버가 스팸 발송에 악용되는 것을 방지",
            "risk": "SMTP relay 미제한 시 외부에서 메일 서버를 통해 스팸/악성 메일 발송 가능",
            "criteria": "relay 기능이 제한되면 양호, 개방되면 취약"
        },
        "U-32": {
            "check_content": "Sendmail restrictqrun 설정 여부 확인",
            "purpose": "Sendmail의 프로그램 실행 기능을 제한하여 보안 취약점 최소화",
            "risk": "restrictqrun 미설정 시 Sendmail을 통한 임의 프로그램 실행 가능",
            "criteria": "설정되면 양호, 미설정이면 취약"
        },
        "U-34": {
            "check_content": "DNS zone transfer 제한 여부 확인",
            "purpose": "AXFR(Zone Transfer) 요청을 제한하여 DNS 정보 노출 방지",
            "risk": "DNS zone transfer가 개방되면 공격자가 전체 DNS 레코드를 획득 가능",
            "criteria": "zone transfer가 제한되면 양호, 개방되면 취약"
        },
        "U-35": {
            "check_content": "Apache 디렉터리 리스팅(Directory Indexes) 비활성화 여부 확인",
            "purpose": "디렉터리 내 파일 목록 노출을 방지하여 정보 유출 차단",
            "risk": "Directory Indexes 활성화 시 디렉터리 내 모든 파일이 노출되어 정보 수집 용이",
            "criteria": "비활성화되면 양호, 활성화되면 취약"
        },
        "U-36": {
            "check_content": "Apache 실행 사용자/그룹 설정 점검",
            "purpose": "Apache를 적절한 권한으로 실행하여 권한 상승 공격 방지",
            "risk": "root나 높은 권한으로 Apache 실행 시 취약점 악용 시 시스템 전체 손상 가능",
            "criteria": "nobody나 www-data 등 낮은 권한으로 실행되면 양호"
        },
        "U-37": {
            "check_content": "Apache 상위 디렉터리 접근 제한(- +SymLinksIfOwnerMatch) 설정 확인",
            "purpose": "상위 디렉터리로의 경로 조작 공격(path traversal) 방지",
            "risk": "상위 디렉터리 접근 제한 미설정 시 ../../../etc/passwd 같은 공격으로 중요 파일 열람 가능",
            "criteria": "SymLinksIfOwnerMatch 등이 설정되면 양호"
        },
        "U-38": {
            "check_content": "Apache 불필요한 파일 제거 여부 확인",
            "purpose": "Apache 설치 시 기본 제공되는 테스트 파일/문서를 제거하여 정보 노출 방지",
            "risk": "manual.html 등 Apache 문서 파일이 남아있으면 서버 정보 및 취약점 정보 노출",
            "criteria": "불필요한 파일이 제거되면 양호"
        },
        "U-39": {
            "check_content": "Apache symbolic link 제한(FollowSymLinks 비활성화) 여부 확인",
            "purpose": "심볼릭 링크를 통한 시스템 파일 접근 공격 방지",
            "risk": "FollowSymLinks 활성화 시 심볼릭 링크를 통해 DocumentRoot 외 파일 접근 가능",
            "criteria": "FollowSymLinks가 비활성화되면 양호"
        },
        "U-40": {
            "check_content": "Apache 파일 업로드/다운로드 크기 제한(LimitRequestBody) 설정 확인",
            "purpose": "과도한 파일 업로드로 인한 서버 자원 고갈 및 DoS 공격 방지",
            "risk": "크기 제한 미설정 시 대용량 파일 반복 업로드로 디스크 가득 참, 서비스 거부 가능",
            "criteria": "합리적인 크기로 제한되면 양호, 미설정이면 취약"
        },
        "U-41": {
            "check_content": "Apache DocumentRoot를 별도 디렉터리로 분리 설정 여부 확인",
            "purpose": "웹 문서를 시스템 디렉터리와 분리하여 시스템 보안 강화",
            "risk": "DocumentRoot가 /etc, /usr 등 시스템 디렉터리면 웹 문서 변조 시 시스템 영향",
            "criteria": "/var/www/html 등 별도 디렉터리면 양호, 시스템 디렉터리면 취약"
        },
        "U-44": {
            "check_content": "root 이외의 UID=0 계정 존재 여부 확인",
            "purpose": "UID 중복으로 인한 권한 혼선 및 감사 추적 불가 방지",
            "risk": "UID=0 계정이 여러 개면 권한 관리가 어려워지고 책임 추적 불가능",
            "criteria": "root만 UID=0이면 양호, 타 계정도 있으면 취약"
        },
        "U-45": {
            "check_content": "su 명령어 사용을 특정 그룹(wheel 등)으로 제한 여부 확인",
            "purpose": "불필요한 권한 상승을 제한하여 관리자 계정 오용 방지",
            "risk": "모든 사용자가 su 가능하면 내부자에 의한 권한 상승 공격 가능",
            "criteria": "su가 특정 그룹으로 제한되면 양호"
        },
        "U-46": {
            "check_content": "패스워드 최소 길이(minlen) 8자 이상 설정 여부 확인",
            "purpose": "짧은 비밀번호 사용으로 인한 무차별 대입 공격 위험 감소",
            "risk": "최소 길이 미설정 시 비밀번호가 추측되기 쉬워 계정 탈취 위험 증가",
            "criteria": "최소 8자 이상 설정되면 양호, 미설정이면 취약"
        },
        "U-47": {
            "check_content": "패스워드 최대 사용기간(PASS_MAX_DAYS) 90일 이하 설정 여부 확인",
            "purpose": "주기적 패스워드 변경으로 유출된 비밀번호 장기 사용 방지",
            "risk": "최대기간 미설정 시 비밀번호를 거의 변경하지 않아 유출 시 장기 악용 가능",
            "criteria": "90일 이하로 설정되면 양호, 미설정이면 취약"
        },
        "U-48": {
            "check_content": "패스워드 최소 사용기간(PASS_MIN_DAYS) 설정 여부 확인",
            "purpose": "패스워드 즉시 재설정 및 재사용 방지",
            "risk": "최소기간 미설정 시 이전 비밀번호를 즉시 재사용하여 보안 정책 회피 가능",
            "criteria": "1일 이상 설정되면 양호, 미설정이면 취약"
        },
        "U-49": {
            "check_content": "불필요하거나 사용되지 않는 계정 존재 여부 확인",
            "purpose": "불필요한 계정으로 인한 권한 오용 및 공격 표면 증가 방지",
            "risk": "불필요 계정이 활성화되어 있으면 계정 탈취 시 공격에 악용 가능",
            "criteria": "불필요 계정이 제거/잠금되면 양호, 활성화되면 취약"
        },
        "U-50": {
            "check_content": "관리자 그룹(root, GID=0) 멤버 최소화 여부 확인",
            "purpose": "관리자 권한을 가진 계정 수를 최소화하여 권한 오용 위험 감소",
            "risk": "관리자 그룹에 불필요 계정이 포함되면 해당 계정 탈취 시 시스템 전체 장악 가능",
            "criteria": "root 그룹에는 root만 포함되면 양호, 타 계정이 있으면 취약"
        },
        "U-51": {
            "check_content": "/etc/group의 GID와 /etc/passwd의 기본 GID 매핑 여부 확인",
            "purpose": "존재하지 않는 계정의 GID가 남아있을 경우 권한 관리 혼선 방지",
            "risk": "사용되지 않는 GID가 남아있으면 권한 오용의 원인이 될 수 있음",
            "criteria": "모든 GID가 적절히 매핑되면 양호, 미사용 GID가 있으면 취약"
        },
        "U-52": {
            "check_content": "/etc/passwd에서 동일한 UID를 가진 계정 존재 여부 확인",
            "purpose": "UID 중복으로 인한 권한 충돌 및 감사 추적 문제 방지",
            "risk": "동일 UID가 여러 계정에 할당되면 계정 권한 추적 및 책임소재가 불분명해짐",
            "criteria": "모든 UID가 고유하면 양호, 중복되면 취약"
        },
        "U-53": {
            "check_content": "로그인 불필요 시스템 계정에 로그인 쉘이 부여되어 있는지 확인",
            "purpose": "시스템 계정의 불필요한 로그인 가능성을 차단하여 공격 표면 감소",
            "risk": "시스템 계정에 로그인 쉘이 있으면 해당 계정 탈취 시 시스템 접근 가능",
            "criteria": "시스템 계정이 /sbin/nologin 등으로 제한되면 양호, 로그인 쉘이 있으면 취약"
        },
        "U-54": {
            "check_content": "세션 타임아웃(TMOUT) 설정값이 600초 이하인지 확인",
            "purpose": "세션 방치로 인한 권한 도용 및 세션 탈취 위험 감소",
            "risk": "세션 타임아웃 미설정 시 장시간 열린 세션이 악용될 수 있음",
            "criteria": "TMOUT이 600초 이하로 설정되면 양호, 미설정이면 취약"
        },
        "U-55": {
            "check_content": "/etc/hosts.lpd 파일의 존재 여부 및 권한 설정 확인",
            "purpose": "레거시 파일(hosts.lpd)로 인한 보안 취약점 차단",
            "risk": "파일 존재 및 권한이 부적절하면 정보 노출 또는 악용될 수 있음",
            "criteria": "파일이 없거나 권한 600으로 제한되면 양호, 권한이 느슨하면 취약"
        },
        "U-56": {
            "check_content": "umask 값이 022 이상인지 확인",
            "purpose": "신규 파일/디렉터리에 과도한 권한이 부여되는 것을 방지",
            "risk": "낮은 umask 값으로 인해 파일/디렉터리가 과도하게 공개될 수 있음",
            "criteria": "umask이 022 이상이면 양호, 미만이면 취약"
        },
        "U-57": {
            "check_content": "사용자 홈디렉터리의 소유자와 권한 설정 확인",
            "purpose": "홈디렉터리 내 민감파일의 무단 접근 및 수정 방지",
            "risk": "홈디렉터리 권한이 느슨하면 다른 사용자가 파일을 읽거나 변경할 수 있음",
            "criteria": "소유자가 해당 계정이고 타 사용자 쓰기 권한이 없으면 양호, 있으면 취약"
        },
         "U-58": {
            "check_content": "일반 사용자 계정의 홈 디렉토리 존재 여부 및 설정 값 확인",
            "purpose": "일반 사용자 계정의 홈 디렉토리가 비어있거나 잘못된 경로로 설정되는 것을 방지",
            "risk": "홈 디렉토리가 '/' 이거나 존재하지 않으면, 파일 저장/권한 관리가 꼬여 보안 취약점 및 운영 상 문제 발생",
            "criteria": "일반 사용자 계정의 홈 디렉토리가 비어있지 않고, '/'가 아니며 실제 경로가 존재하면 양호"
        },
        "U-59": {
            "check_content": "/etc 및 /home 등 주요 경로 내 숨겨진 파일 및 디렉토리 존재 여부 확인",
            "purpose": "관리되지 않는 숨김 파일/디렉터리(.파일, .디렉터리)를 점검하여 악성 코드나 비인가 설정 파일을 탐지",
            "risk": "/etc 내 숨김 파일/디렉터리는 악성 설정/백도어로 악용될 수 있고, /home 내 숨김 파일은 사용자 행위를 위장한 악성 파일일 수 있음",
            "criteria": "/etc, /home 내 불필요하거나 의심스러운 숨김 파일/디렉터리가 없으면 양호, 존재하면 취약"
        },
        "U-60": {
            "check_content": "원격 접속 시 SSH 사용 여부 및 Telnet/FTP 등 비암호화 프로토콜 사용 여부 확인",
            "purpose": "원격 접속에 대해 SSH만 사용하도록 하고, Telnet/FTP 같은 평문 프로토콜을 제거하여 도청 및 세션 탈취 방지",
            "risk": "Telnet/FTP 사용 시 계정/비밀번호가 평문으로 전송되어 스니핑 공격에 의해 쉽게 탈취될 수 있음",
            "criteria": "SSH 서비스는 활성 상태이며, Telnet/FTP 서비스가 설치/실행되지 않은 경우 양호, 그렇지 않으면 취약"
        },
        "U-61": {
            "check_content": "FTP 서비스(데몬 및 패키지) 비활성화 여부 확인",
            "purpose": "불필요한 FTP 서비스를 제거하여 평문 전송 및 계정 탈취, 디렉터리 노출 등의 위험을 줄이기 위함",
            "risk": "FTP 서비스가 활성화되어 있으면 계정 정보 평문 전송, 디렉터리/파일 노출, 취약한 FTP 데몬 악용 등의 위험 존재",
            "criteria": "inetd 기반 FTP 항목이 없고, vsftpd/proftpd/pure-ftpd 등 FTP 데몬 및 패키지가 설치·실행되지 않으면 양호"
        },
        "U-62": {
            "check_content": "ftp 기본 계정의 로그인 Shell이 /bin/false 등으로 제한되어 있는지 확인",
            "purpose": "ftp 계정을 대화형 로그인에 사용하지 못하도록 제한하여 쉘 획득 및 권한 탈취 방지",
            "risk": "ftp 계정에 /bin/bash 등 정상 쉘이 부여되어 있으면, FTP 서비스 계정으로 직접 로그인하여 시스템을 악용할 수 있음",
            "criteria": "ftp 계정이 존재하지 않거나, 존재 시 Shell이 /bin/false 등 비로그인 쉘이면 양호, 그렇지 않으면 취약"
        },
        "U-63": {
            "check_content": "ftpusers 및 FTP 접근제어 설정파일의 소유자/권한 설정 확인",
            "purpose": "FTP 접근제어 파일을 root만 관리하도록 하여 비인가자의 수정/우회 방지",
            "risk": "ftpusers 권한이 느슨하면 공격자가 파일을 수정해 차단 계정을 제거하거나 우회할 수 있음",
            "criteria": "ftpusers 파일의 소유자가 root이고, 권한이 640 이하이면 양호"
        },
        "U-64": {
            "check_content": "FTP 서비스 사용 시 root 계정의 직접 FTP 접속 차단 여부 확인",
            "purpose": "root 계정 비밀번호가 FTP 평문 전송 중 노출되는 것을 방지",
            "risk": "root 계정 FTP 접속 허용 시 스니핑 등으로 관리자 계정이 탈취될 위험이 있음",
            "criteria": "FTP 서비스가 비활성화이거나, 활성화 상태에서 root 계정 접속을 차단하면 양호"
        },
        "U-65": {
            "check_content": "at 명령어 및 at.allow/at.deny 파일 소유자/권한 설정 확인",
            "purpose": "일반 사용자의 임의 예약 작업 실행을 제한하여 시스템 오용을 방지",
            "risk": "at 서비스를 일반 사용자가 사용할 수 있으면 불법적인 예약 작업으로 시스템 피해가 발생할 수 있음",
            "criteria": "at 명령어 일반사용자 금지 및 at 관련 파일 권한이 640 이하이면 양호"
        },
        "U-66": {
            "check_content": "SNMP 데몬(snmpd 등) 구동 여부 확인",
            "purpose": "불필요한 SNMP 서비스 구동을 막아 시스템 정보 노출을 방지",
            "risk": "SNMP 서비스 활성화 시 시스템 정보 유출 및 설정 변경 공격이 가능",
            "criteria": "SNMP 서비스를 사용하지 않으면 양호, 사용하는 경우 취약"
        },
        "U-67": {
            "check_content": "SNMP Community String이 기본값(public/private)인지 확인",
            "purpose": "공개된 기본 커뮤니티 문자열 사용을 막아 SNMP를 통한 정보 유출/권한 탈취 방지",
            "risk": "community가 public/private이면 공격자가 쉽게 SNMP로 접속해 설정 조회/수정 및 DoS 공격 등 수행 가능",
            "criteria": "SNMP Community 이름이 public, private가 아니면 양호, public/private이면 취약"
        },
        "U-68": {
            "check_content": "로그온 시 경고 메시지 제공 점검",
            "purpose": "로그인 시 경고 배너를 표시하여 법적 책임 고지 및 무단 접속 경고",
            "risk": "경고 메시지 미제공 시 법적 대응 미흡 및 시스템 정보 노출 가능",
            "criteria": "/etc/motd 또는 /etc/issue.net에 경고 메시지가 설정되어 있으면 양호"
        },
        "U-69": {
            "check_content": "NFS 설정파일 접근권한 점검",
            "purpose": "/etc/exports 파일 권한 설정으로 NFS 공유 설정 무단 변경 방지",
            "risk": "exports 파일 권한 느슨 시 공격자가 공유 설정 변조하여 파일 시스템 노출 가능",
            "criteria": "/etc/exports 소유자 root, 권한 644 이하면 양호"
        },
        "U-70": {
            "check_content": "expn, vrfy 명령어 제한 점검",
            "purpose": "SMTP expn/vrfy 명령어 제한으로 메일 계정 열거 공격 방지",
            "risk": "expn/vrfy 명령어 허용 시 공격자가 유효 계정 목록 수집 가능",
            "criteria": "Sendmail 설정에서 expn, vrfy 명령어가 제한되어 있으면 양호"
        },
        "U-71": {
            "check_content": "Apache 웹 서비스 정보 숨김 점검",
            "purpose": "Apache 버전 및 OS 정보 노출 방지로 타깃 공격 회피",
            "risk": "ServerTokens, ServerSignature 설정 부적절 시 Apache 버전/OS 정보 노출로 취약점 공격 용이",
            "criteria": "ServerTokens Prod, ServerSignature Off 설정되면 양호"
        },
        "U-72": {
            "check_content": "정책에 따른 시스템 로깅 설정 점검",
            "purpose": "적절한 로그 수집 정책 설정으로 보안 사고 추적 및 분석 가능하게 함",
            "risk": "로깅 설정 미흡 시 보안 사고 발생 시 원인 파악 불가",
            "criteria": "/etc/rsyslog.conf 또는 /etc/syslog.conf에 주요 로그가 수집되도록 설정되면 양호"
        },
    }
    
    # 간단한 명령어 예시 매핑 (각 항목에서 어떤 리눅스 커맨드를 썼는지 명시)
    command_map = {
        "U-01": '''grep -i '^PermitRootLogin' /etc/ssh/sshd_config''',
        "U-02": '''grep -E 'minlen|lcredit|ucredit|dcredit' /etc/security/pwquality.conf /etc/pam.d/system-auth''',
        "U-03": '''grep -E 'deny|unlock_time' /etc/pam.d/system-auth /etc/pam.d/password-auth''',
        "U-04": '''grep '^root:' /etc/passwd; ls -l /etc/shadow''',
        "U-05": r'''echo $PATH | grep -E '(^:|::|:\.$)' ''',
        "U-06": '''find / -nouser -o -nogroup 2>/dev/null''',
        "U-07": '''ls -l /etc/passwd''',
        "U-08": '''ls -l /etc/shadow''',
        "U-09": '''ls -l /etc/hosts''',
        "U-10": '''ls -l /etc/inetd.conf /etc/xinetd.conf 2>/dev/null''',
        "U-11": '''ls -l /etc/rsyslog.conf /etc/syslog.conf 2>/dev/null''',
        "U-12": '''ls -l /etc/services''',
        "U-13": '''find / -perm -4000 -o -perm -2000 2>/dev/null''',
        "U-14": '''find /home -name '.*' -type f 2>/dev/null | xargs ls -l''',
        "U-15": '''find / -perm -002 -type f 2>/dev/null''',
        "U-16": '''find /dev -type f 2>/dev/null''',
        "U-17": '''find /home -name '.rhosts' -o -name 'hosts.equiv' 2>/dev/null''',
        "U-18": '''ls -l /etc/hosts.allow /etc/hosts.deny 2>/dev/null''',
        "U-19": '''cat /etc/motd /etc/issue.net 2>/dev/null''',
        "U-20": '''grep -i '^ftp' /etc/passwd; ps -ef | grep ftp''',
        "U-21": '''systemctl list-unit-files | egrep 'rlogin|rsh|rexec' ''',
        "U-22": '''ls -l /etc/crontab /etc/cron.* /var/spool/cron/* 2>/dev/null''',
        "U-23": '''grep -E 'echo|discard|daytime|chargen' /etc/inetd.conf /etc/xinetd.d/* 2>/dev/null''',
        "U-24": '''systemctl status nfs-server || ps -ef | grep nfsd''',
        "U-25": '''cat /etc/exports 2>/dev/null''',
        "U-26": '''systemctl status autofs || ps -ef | grep automount''',
        "U-27": '''systemctl list-unit-files | grep rpc; ps -ef | grep rpc''',
        "U-28": '''systemctl status nis || ps -ef | grep ypserv''',
        "U-29": '''systemctl status tftp || systemctl status talkd || ps -ef | egrep 'tftpd|talkd' ''',
        "U-30": '''sendmail -d0.1 -bv root 2>&1 | head -n 20''',
        "U-31": '''postconf -n | egrep 'relay' || grep -i relay /etc/mail/* 2>/dev/null''',
        "U-32": '''grep -i restrictqrun /etc/mail/* 2>/dev/null''',
        "U-34": '''dig AXFR @localhost example.com''',
        "U-35": '''apachectl -M || httpd -M; grep -i 'Indexes' /etc/httpd/conf* -R 2>/dev/null''',
        "U-36": '''ps -eo user,group,comm | egrep 'httpd|apache2' ''',
        "U-37": '''grep -R 'SymLinksIfOwnerMatch' /etc/httpd -n 2>/dev/null''',
        "U-38": '''ls -la /var/www/html | egrep 'manual|test' ''',
        "U-39": '''grep -R 'FollowSymLinks' /etc/httpd -n 2>/dev/null''',
        "U-40": '''grep -R 'LimitRequestBody' /etc/httpd -n 2>/dev/null''',
        "U-41": '''apachectl -V | grep -i 'HTTPD_ROOT' ; apachectl -t -D DUMP_VHOSTS''',
        "U-44": '''awk -F: '$3==0{print $1":"$3}' /etc/passwd''',
        "U-45": '''ls -l /bin/su /usr/bin/su 2>/dev/null; grep -E '^auth.*pam_wheel' /etc/pam.d/* 2>/dev/null''',
        "U-46": '''grep -E '^minlen|^lcredit|^ucredit' /etc/security/pwquality.conf /etc/pam.d/* 2>/dev/null''',
        "U-47": '''grep -E '^PASS_MAX_DAYS' /etc/login.defs /etc/default/* 2>/dev/null''',
        "U-48": '''grep -E '^PASS_MIN_DAYS' /etc/login.defs /etc/default/* 2>/dev/null''',
        "U-49": '''awk -F: '$3>=1000 && $3!=65534{print $1":"$3}' /etc/passwd''',
        "U-50": '''getent group 0 || grep -E '^root:' /etc/group''',
        "U-51": '''awk -F: '{print $3}' /etc/group | while read g; do getent passwd $g >/dev/null || echo $g; done''',
        "U-52": '''awk -F: '{print $3":"$1}' /etc/passwd | sort | uniq -d''',
        "U-53": '''awk -F: '$1!~/(root|daemon|bin)/ && $7 ~ "/bin/bash|/bin/sh/"{print $1":"$7}' /etc/passwd''',
        "U-54": '''grep -E '^TMOUT' /etc/profile /etc/bashrc /etc/profile.d/* 2>/dev/null''',
        "U-55": '''ls -l /etc/hosts.lpd 2>/dev/null || echo 'absent' ''',
        "U-56": '''umask''',
        "U-57": '''ls -ld /home/* 2>/dev/null | awk '{print $3":"$1":"$9}' ''',
        "U-58": '''awk -F: '$3>=1000{print $1":"$3":"$6}' /etc/passwd''',
        "U-59": '''find /etc /home -name '.*' -print 2>/dev/null''',
        "U-60": '''systemctl is-active ssh ; ss -tln | grep ':22 ' ; dpkg -l | grep telnetd ; ps -ef | grep telnetd | grep -v grep ; dpkg -l | grep -E 'vsftpd|proftpd|pure-ftpd' ; ps -ef | egrep 'vsftpd|proftpd|pure-ftpd' | grep -v grep''',
        "U-61": '''grep -i ftp /etc/inetd.conf 2>/dev/null ; ps -ef | egrep 'vsftpd|proftpd|pure-ftpd' | grep -v grep ; dpkg -l | grep -E 'vsftpd|proftpd|pure-ftpd' ''',
        "U-62": '''grep '^ftp:' /etc/passwd 2>/dev/null || getent passwd ftp''',
        "U-63": '''ls -al /etc/ftpusers /etc/ftpd/ftpusers /etc/vsftpd/ftpusers /etc/vsftpd.ftpusers /etc/vsftpd/user_list /etc/vsftpd.user_list 2>/dev/null''',
        "U-64": '''ps -ef | egrep 'vsftpd|proftpd|in.ftpd|pure-ftpd' ; cat /etc/ftpusers /etc/ftpd/ftpusers /etc/vsftpd/ftpusers /etc/vsftpd.ftpusers /etc/vsftpd/user_list /etc/vsftpd.user_list 2>/dev/null''',
        "U-65": '''ls -l /usr/bin/at /etc/at.allow /etc/at.deny 2>/dev/null''',
        "U-66": '''ps -ef | grep -i snmpd ; systemctl status snmpd 2>/dev/null''',
        "U-67": '''grep -i 'public\\|private' /etc/snmp/snmpd.conf 2>/dev/null''',
        "U-68": '''cat /etc/motd /etc/issue /etc/issue.net 2>/dev/null''',
        "U-69": '''ls -l /etc/exports 2>/dev/null''',
        "U-70": '''grep -E 'O PrivacyOptions|O noexpn|O novrfy' /etc/mail/sendmail.cf 2>/dev/null''',
        "U-71": '''grep -E 'ServerTokens|ServerSignature' /etc/httpd/conf/httpd.conf /etc/apache2/apache2.conf 2>/dev/null''',
        "U-72": '''cat /etc/rsyslog.conf /etc/syslog.conf 2>/dev/null | grep -v '^#' ''',


    }

    seen_codes = set(r.get('code') for r in reports)

    # U-28 ~ U-57 항목만 필터
    u_codes = ['U-01', 'U-02', 'U-03', 'U-04', 'U-05', 'U-06', 'U-07', 'U-08', 'U-09', 'U-10',
               'U-11', 'U-12', 'U-13', 'U-14', 'U-15', 'U-16', 'U-17', 'U-18', 'U-19', 'U-20',
               'U-21', 'U-22', 'U-23', 'U-24', 'U-25', 'U-26', 'U-27', 'U-28', 'U-29', 'U-30',
               'U-31', 'U-32', 'U-34', 'U-35', 'U-36', 'U-37', 'U-38', 'U-39', 'U-40', 'U-41',
               'U-44', 'U-45', 'U-46', 'U-47', 'U-48', 'U-49', 'U-50', 'U-51', 'U-52', 'U-53',
               'U-54', 'U-55', 'U-56', 'U-57', 'U-58', 'U-59', 'U-60', 'U-61', 'U-62', 'U-63',
               'U-64', 'U-65', 'U-66', 'U-67', 'U-68', 'U-69', 'U-70', 'U-71', 'U-72']

    
    # 결과를 엑셀로 저장 (U-28~U-57 범위 포함)
    now = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    try:
        hostname_for_export = os.uname().nodename if hasattr(os, "uname") else os.environ.get('COMPUTERNAME', 'unknown')
    except:
        hostname_for_export = os.environ.get('COMPUTERNAME', 'unknown')
    
    excel_name = f"security_check_{hostname_for_export}_{now}.xlsx"
    excel_path = os.path.join(os.path.dirname(__file__), excel_name)
    export_structured_report_to_excel(excel_path, report_descriptions)

if __name__ == "__main__":
    main()
