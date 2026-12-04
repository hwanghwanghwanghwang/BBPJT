from __future__ import annotations

from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


CATEGORY_MAP = {
    "재사용": "재사용",
    "사내 재배치": "재사용",
    "재배치": "재사용",
    "사용": "재사용",
    "수리 후 사용": "재사용",
    "부품 활용": "재활용·매각",
    "부품 회수": "재활용·매각",
    "재활용": "재활용·매각",
    "매각": "재활용·매각",
    "폐기": "폐기",
}


def _safe_num(value: Any) -> float:
    return float(value) if pd.notna(value) else 0.0


def build_analysis(
    records: pd.DataFrame,
    validation: pd.DataFrame,
    start_date: date,
    end_date: date,
) -> dict[str, Any]:
    data = records.copy()
    data["처리분류"] = data["처리결과"].map(
        lambda value: CATEGORY_MAP.get(str(value).strip(), "분류 확인 필요")
    )
    count = len(data)
    quantity = _safe_num(data["수량"].sum())
    amount = _safe_num(data["최종금액"].sum())
    recyclable_count = int(data["처리분류"].eq("재활용·매각").sum())
    kpis = {
        "건수": count,
        "수량": quantity,
        "금액": amount,
        "재활용비중": (100 * recyclable_count / count) if count else 0.0,
    }

    month_data = data.assign(월=data["발생일자"].dt.to_period("M").astype(str))
    monthly = (
        month_data.groupby(["월", "처리결과"], dropna=False)
        .agg(건수=("품목", "size"), 수량=("수량", "sum"), 최종금액=("최종금액", "sum"))
        .reset_index()
        .sort_values(["월", "처리결과"])
    )
    yearly = (
        data.assign(연도=data["발생일자"].dt.year)
        .groupby(["연도", "처리결과"], dropna=False)
        .agg(건수=("품목", "size"), 수량=("수량", "sum"), 최종금액=("최종금액", "sum"))
        .reset_index()
        .sort_values(["연도", "처리결과"])
    )
    by_item = (
        data.groupby("품목", dropna=False)
        .agg(건수=("품목", "size"), 총수량=("수량", "sum"), 최종금액=("최종금액", "sum"))
        .reset_index()
        .sort_values("최종금액", ascending=False)
    )
    by_disposition = (
        data.groupby("처리결과", dropna=False)
        .agg(건수=("품목", "size"), 수량=("수량", "sum"), 최종금액=("최종금액", "sum"))
        .reset_index()
        .sort_values("건수", ascending=False)
    )
    by_reason = (
        data.groupby("발생사유", dropna=False)
        .agg(건수=("품목", "size"), 총수량=("수량", "sum"), 최종금액=("최종금액", "sum"))
        .reset_index()
        .sort_values("건수", ascending=False)
    )

    observations = [
        f"선택 조건에서 불용품 처리 {count:,}건, 수량 {quantity:,.0f}, 최종 금액 {amount:,.0f}이 집계되었습니다."
    ]
    if not by_disposition.empty:
        top = by_disposition.iloc[0]
        observations.append(
            f"기록 건수가 가장 많은 최종 처리 결과는 '{top['처리결과']}' "
            f"{int(top['건수']):,}건입니다."
        )
    if not by_item.empty:
        top_item = by_item.iloc[0]
        observations.append(
            f"최종 금액이 가장 큰 품목은 '{top_item['품목']}' "
            f"({float(top_item['최종금액']):,.0f})입니다."
        )
    unknown = int(data["처리분류"].eq("분류 확인 필요").sum())
    if unknown:
        values = sorted(data.loc[data["처리분류"].eq("분류 확인 필요"), "처리결과"].astype(str).unique())
        observations.append(
            f"정의된 재사용·재활용·폐기 항목으로 분류되지 않은 결과 {unknown}건({', '.join(values)})은 기준 확인이 필요합니다."
        )
    if not validation.empty:
        duplicate_count = int(validation["구분"].eq("중복 제외").sum())
        invalid_count = int(validation["구분"].eq("필수값 오류").sum())
        if duplicate_count:
            observations.append(
                f"중복으로 판단해 집계에서 제외한 행이 {duplicate_count}건 있습니다. 원본 기록의 중복 여부와 관리번호를 확인해 주세요."
            )
        if invalid_count:
            observations.append(
                f"필수값 오류 {invalid_count}건은 집계에서 제외했습니다. 원본 자료의 날짜·수량·금액·처리 결과를 확인해 주세요."
            )
    observations.append(
        "자료에는 생산 목표, 불량률, 재사용 수요, 매각 단가의 적정성 및 폐기 규정 준수 정보가 없어 해당 원인이나 성과는 판정하지 않았습니다."
    )
    checks = []
    if validation.empty:
        checks.append("현재 업로드한 자료에서 중복 제외 또는 필수값 오류가 발견되지 않았습니다.")
    else:
        duplicate_count = int(validation["구분"].eq("중복 제외").sum())
        invalid_count = int(validation["구분"].eq("필수값 오류").sum())
        if duplicate_count:
            checks.append(f"중복으로 제외한 {duplicate_count}개 행은 관리번호와 원본 장부를 대조해 실제 중복인지 확인해야 합니다.")
        if invalid_count:
            checks.append(f"필수값 오류 {invalid_count}개 행은 원본 날짜·수량·처리 결과·금액을 보완해야 합니다.")
    checks.append("폐기 규정 준수와 증빙, 재사용 부서 수요, 매각 금액의 적정성은 제공 데이터만으로 확인할 수 없습니다.")
    actions = [
        "중복 제외 행은 관리번호와 원본 장부를 대조하여 중복 판정이 정확한지 검토합니다.",
        "품목별 재사용 수요와 담당 부서를 확인하고, 결과 및 인수 기록을 보완합니다.",
        "재활용·매각 금액의 산출 근거와 폐기 승인·증빙을 관련 사내 규정에 따라 확인합니다.",
    ]

    return {
        "records": data,
        "validation": validation.copy(),
        "start_date": start_date,
        "end_date": end_date,
        "kpis": kpis,
        "연도별": yearly,
        "월별": monthly,
        "품목별": by_item,
        "처리별": by_disposition,
        "사유별": by_reason,
        "의견": observations,
        "주요확인": checks,
        "후속조치": actions,
    }


def _table_rows(frame: pd.DataFrame) -> list[list[Any]]:
    rows = []
    for row in frame.itertuples(index=False, name=None):
        converted = []
        for value in row:
            if pd.isna(value):
                converted.append("")
            elif isinstance(value, (pd.Timestamp, datetime)):
                converted.append(value.strftime("%Y-%m-%d"))
            elif isinstance(value, float):
                converted.append(round(value, 2))
            else:
                converted.append(value)
        rows.append(converted)
    return rows


def create_excel_report(analysis: dict[str, Any]) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "종합 요약"
    navy = "18324F"
    teal = "168C83"
    pale = "EAF2F8"
    white = "FFFFFF"
    thin_gray = Side(style="thin", color="D8E0EA")

    ws.merge_cells("A1:D1")
    ws["A1"] = "불용품 처리 실적 분석"
    ws["A1"].font = Font(name="맑은 고딕", size=18, bold=True, color=white)
    ws["A1"].fill = PatternFill("solid", fgColor=navy)
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 34
    ws.append(["분석 기간", f"{analysis['start_date']} ~ {analysis['end_date']}", "작성 시각", datetime.now().strftime("%Y-%m-%d %H:%M")])
    ws.append([])
    ws.append(["주요 지표", "값"])
    for cell in ws[4]:
        cell.fill = PatternFill("solid", fgColor=teal)
        cell.font = Font(name="맑은 고딕", bold=True, color=white)
    kpis = analysis["kpis"]
    for label, value in [
        ("처리 기록", kpis["건수"]),
        ("처리 수량", kpis["수량"]),
        ("최종 금액 합계", kpis["금액"]),
        ("재활용·매각 비중(건수 기준)", kpis["재활용비중"] / 100),
    ]:
        ws.append([label, value])
    ws["B5"].number_format = '#,##0'
    ws["B6"].number_format = '#,##0.##'
    ws["B7"].number_format = '#,##0'
    ws["B8"].number_format = "0.0%"
    row = 12
    ws.cell(row, 1, "분석 의견 및 확인 사항")
    ws.cell(row, 1).font = Font(name="맑은 고딕", bold=True, color=navy, size=12)
    for offset, note in enumerate(analysis["의견"], 1):
        ws.cell(row + offset, 1, f"• {note}")
        ws.merge_cells(start_row=row + offset, start_column=1, end_row=row + offset, end_column=4)
        ws.cell(row + offset, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row + offset].height = 34
    ws.column_dimensions["A"].width = 38
    for col in "BCD":
        ws.column_dimensions[col].width = 22

    sheet_specs = [
        ("통합 불용품 실적", analysis["records"].drop(columns=["처리분류"], errors="ignore")),
        ("연도별 분석", analysis["연도별"]),
        ("월별 분석", analysis["월별"]),
        ("처리결과별 분석", analysis["처리별"]),
        ("품목별 분석", analysis["품목별"]),
        ("발생사유별 분석", analysis["사유별"]),
        ("데이터 검증 결과", analysis["validation"]),
    ]
    for title, frame in sheet_specs:
        sheet = wb.create_sheet(title)
        sheet.append([title])
        sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, len(frame.columns)))
        sheet["A1"].font = Font(name="맑은 고딕", size=16, bold=True, color=white)
        sheet["A1"].fill = PatternFill("solid", fgColor=navy)
        sheet.row_dimensions[1].height = 30
        if frame.empty and len(frame.columns) == 0:
            sheet.append(["해당 데이터가 없습니다."])
            continue
        headers = [str(column) for column in frame.columns]
        sheet.append(headers)
        for cell in sheet[2]:
            cell.font = Font(name="맑은 고딕", bold=True, color=white)
            cell.fill = PatternFill("solid", fgColor=teal)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for values in _table_rows(frame):
            sheet.append(values)
        sheet.freeze_panes = "A3"
        sheet.auto_filter.ref = sheet.dimensions
        for column_cells in sheet.columns:
            col_letter = get_column_letter(column_cells[0].column)
            max_length = max((len(str(cell.value or "")) for cell in column_cells[:100]), default=12)
            sheet.column_dimensions[col_letter].width = min(max(max_length + 2, 12), 38)
        for row_cells in sheet.iter_rows(min_row=3):
            for cell in row_cells:
                cell.border = Border(bottom=thin_gray)
                cell.alignment = Alignment(vertical="top", wrap_text=False)
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0.##;[Red]-#,##0.##'
        if title == "통합 불용품 실적" and not frame.empty:
            disposition_col = frame.columns.get_loc("처리결과") + 1
            letter = get_column_letter(disposition_col)
            last_row = sheet.max_row
            sheet.conditional_formatting.add(
                f"{letter}3:{letter}{last_row}",
                FormulaRule(
                    formula=[f'${letter}3="폐기"'],
                    fill=PatternFill("solid", fgColor="FCE8E6"),
                    font=Font(color="B3261E", bold=True),
                ),
            )
            sheet.conditional_formatting.add(
                f"{letter}3:{letter}{last_row}",
                FormulaRule(
                    formula=[f'OR(${letter}3="재활용",${letter}3="매각")'],
                    fill=PatternFill("solid", fgColor="E1F3EE"),
                    font=Font(color="137568", bold=True),
                ),
            )
        if title == "데이터 검증 결과" and frame.empty:
            sheet.cell(3, 1, "중복 또는 필수값 오류 없음")

    output = BytesIO()
    wb.save(output)
    return output.getvalue()


def save_report_files(word_bytes: bytes, excel_bytes: bytes, output_dir: Path) -> tuple[Path, Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = f"불용품_분석_{datetime.now():%Y%m%d_%H%M%S}"
    index = 0
    while True:
        suffix = "" if index == 0 else f"_{index:02d}"
        word_path = output_dir / f"{stem}{suffix}.docx"
        excel_path = output_dir / f"{stem}{suffix}.xlsx"
        if not word_path.exists() and not excel_path.exists():
            break
        index += 1
    word_path.write_bytes(word_bytes)
    excel_path.write_bytes(excel_bytes)
    return word_path, excel_path


def _chart_image(analysis: dict[str, Any]) -> BytesIO:
    monthly = analysis["월별"]
    fig, axis = plt.subplots(figsize=(8, 3.4))
    if monthly.empty:
        axis.text(0.5, 0.5, "선택 조건에 해당하는 월별 데이터가 없습니다.", ha="center", va="center")
        axis.axis("off")
    else:
        plot_data = monthly.assign(
            처리결과=monthly["처리결과"].map(
                {"재활용": "Recycling", "재사용": "Reuse", "폐기": "Disposal"}
            ).fillna("Verify")
        )
        pivot = plot_data.pivot_table(index="월", columns="처리결과", values="건수", aggfunc="sum", fill_value=0)
        pivot.plot(kind="bar", stacked=True, ax=axis, color=["#168C83", "#5384D6", "#E6A23C", "#9AA6B2"])
        axis.set_ylabel("Records")
        axis.set_xlabel("Month")
        axis.set_xlabel("")
        axis.legend(title="", frameon=False, ncol=4, loc="upper left")
        axis.grid(axis="y", alpha=0.2)
        axis.spines[["top", "right"]].set_visible(False)
    fig.tight_layout()
    image = BytesIO()
    fig.savefig(image, format="png", dpi=150, bbox_inches="tight")
    plt.close(fig)
    image.seek(0)
    return image


def create_word_report(analysis: dict[str, Any], template_path: Path) -> bytes:
    if not template_path.exists():
        raise FileNotFoundError(f"Word 양식 파일이 없습니다: {template_path}")
    doc = Document(str(template_path))
    replacements = {
        "{{TITLE}}": "불용품 처리 실적 분석 보고서",
        "{{GENERATED_AT}}": datetime.now().strftime("%Y년 %m월 %d일 %H:%M"),
        "{{PERIOD}}": f"{analysis['start_date']} ~ {analysis['end_date']}",
        "{{OVERVIEW}}": (
            f"선택한 발생 기간과 화면의 동일 필터를 적용하여 불용품 처리 기록 "
            f"{analysis['kpis']['건수']:,}건을 집계했습니다. 중복 기록과 필수값 오류는 "
            "검증 후 집계에서 제외했으며, 원자료에 없는 원인은 추정하지 않았습니다."
        ),
        "{{TOTAL_RECORDS}}": f"{analysis['kpis']['건수']:,}건",
        "{{TOTAL_QUANTITY}}": f"{analysis['kpis']['수량']:,.0f}",
        "{{TOTAL_AMOUNT}}": f"{analysis['kpis']['금액']:,.0f}",
        "{{RECYCLING_RATE}}": f"{analysis['kpis']['재활용비중']:.1f}%",
        "{{OPINION}}": "\n".join(f"• {line}" for line in analysis["의견"]),
        "{{CHECKS}}": "\n".join(f"• {line}" for line in analysis["주요확인"]),
        "{{ACTIONS}}": "\n".join(
            f"{index}. {action}" for index, action in enumerate(analysis["후속조치"], 1)
        ),
    }
    markers = {
        "{{YEAR_TABLE}}": analysis["연도별"],
        "{{MONTHLY_TABLE}}": analysis["월별"],
        "{{ITEM_TABLE}}": analysis["품목별"],
        "{{ISSUES_TABLE}}": analysis["validation"],
    }

    def replace_in_paragraph(paragraph: Any) -> None:
        text = paragraph.text
        for marker, value in replacements.items():
            if marker in text:
                text = text.replace(marker, value)
        if text != paragraph.text:
            paragraph.text = text

    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph)

    for paragraph in list(doc.paragraphs):
        marker = next((m for m in markers if m in paragraph.text), None)
        if marker is None:
            continue
        frame = markers[marker]
        if frame.empty:
            paragraph.text = "해당 데이터가 없습니다."
            continue
        table = doc.add_table(rows=1, cols=len(frame.columns))
        table.style = "Light Shading Accent 1"
        for idx, heading in enumerate(frame.columns):
            table.rows[0].cells[idx].text = str(heading)
        for values in _table_rows(frame):
            cells = table.add_row().cells
            for idx, value in enumerate(values):
                cells[idx].text = str(value)
        paragraph._p.addnext(table._tbl)
        paragraph.text = ""

    for paragraph in list(doc.paragraphs):
        if "{{CHART}}" in paragraph.text:
            paragraph.text = ""
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.add_run().add_picture(_chart_image(analysis), width=Inches(6.2))
            break

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.name = "맑은 고딕"
                        run.font.size = Pt(9)
                        run.font.color.rgb = RGBColor(35, 51, 72)
    output = BytesIO()
    doc.save(output)
    return output.getvalue()
