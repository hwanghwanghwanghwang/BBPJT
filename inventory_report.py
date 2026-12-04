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
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor as PptRGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt as PptPt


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


def create_powerpoint_report(analysis: dict[str, Any]) -> bytes:
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)
    blank_layout = presentation.slide_layouts[6]

    navy = PptRGBColor(24, 50, 79)
    teal = PptRGBColor(22, 140, 131)
    blue = PptRGBColor(83, 132, 214)
    amber = PptRGBColor(230, 162, 60)
    pale = PptRGBColor(244, 247, 251)
    ink = PptRGBColor(45, 59, 76)
    muted = PptRGBColor(99, 114, 132)
    white = PptRGBColor(255, 255, 255)
    red = PptRGBColor(179, 38, 30)

    def add_text(
        slide: Any,
        text: str,
        x: float,
        y: float,
        w: float,
        h: float,
        size: float = 16,
        color: PptRGBColor = ink,
        bold: bool = False,
        align: Any = PP_ALIGN.LEFT,
    ) -> Any:
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        frame = box.text_frame
        frame.clear()
        frame.word_wrap = True
        frame.margin_left = Inches(0.06)
        frame.margin_right = Inches(0.06)
        frame.margin_top = Inches(0.03)
        frame.margin_bottom = Inches(0.03)
        paragraph = frame.paragraphs[0]
        paragraph.alignment = align
        run = paragraph.add_run()
        run.text = str(text)
        run.font.name = "Malgun Gothic"
        run.font.size = PptPt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        return box

    def add_background(slide: Any) -> None:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = pale

    def add_heading(slide: Any, title: str, page: int) -> None:
        add_background(slide)
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = teal
        bar.line.fill.background()
        add_text(slide, title, 0.62, 0.34, 11.8, 0.52, 25, navy, True)
        add_text(slide, "불용품 관리 실적 분석", 0.64, 7.12, 8.5, 0.2, 9, muted)
        add_text(slide, f"{page:02d}", 12.1, 7.08, 0.55, 0.25, 10, muted, align=PP_ALIGN.RIGHT)

    def add_panel(slide: Any, x: float, y: float, w: float, h: float) -> Any:
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x), Inches(y), Inches(w), Inches(h),
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = white
        shape.line.color.rgb = PptRGBColor(224, 231, 239)
        return shape

    def add_table(
        slide: Any,
        frame: pd.DataFrame,
        x: float,
        y: float,
        w: float,
        h: float,
        max_rows: int = 8,
    ) -> None:
        if frame.empty:
            add_text(slide, "선택 조건에 해당하는 데이터가 없습니다.", x + 0.1, y + 0.15, w - 0.2, 0.4, 13, muted)
            return
        display = frame.head(max_rows).copy()
        table = slide.shapes.add_table(
            len(display) + 1, len(display.columns),
            Inches(x), Inches(y), Inches(w), Inches(h),
        ).table
        table.rows[0].height = Inches(0.42)
        for row_idx in range(1, len(display) + 1):
            table.rows[row_idx].height = Inches((h - 0.42) / len(display))
        for col_idx, name in enumerate(display.columns):
            cell = table.cell(0, col_idx)
            cell.text = str(name)
            cell.fill.solid()
            cell.fill.fore_color.rgb = navy
        for row_idx, values in enumerate(_table_rows(display), 1):
            for col_idx, value in enumerate(values):
                cell = table.cell(row_idx, col_idx)
                if isinstance(value, float):
                    cell.text = f"{value:,.2f}".rstrip("0").rstrip(".")
                elif isinstance(value, int):
                    cell.text = f"{value:,}"
                else:
                    cell.text = str(value)
                cell.fill.solid()
                cell.fill.fore_color.rgb = white if row_idx % 2 else pale
        for row_idx in range(len(display) + 1):
            for col_idx in range(len(display.columns)):
                cell = table.cell(row_idx, col_idx)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.margin_left = Inches(0.08)
                cell.margin_right = Inches(0.06)
                cell.margin_top = Inches(0.03)
                cell.margin_bottom = Inches(0.03)
                for paragraph in cell.text_frame.paragraphs:
                    paragraph.alignment = PP_ALIGN.LEFT
                    for run in paragraph.runs:
                        run.font.name = "Malgun Gothic"
                        run.font.size = PptPt(10)
                        run.font.bold = row_idx == 0
                        run.font.color.rgb = white if row_idx == 0 else ink

    # Cover
    slide = presentation.slides.add_slide(blank_layout)
    add_background(slide)
    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.22), Inches(7.5)
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = teal
    accent.line.fill.background()
    add_text(slide, "업무 실적 분석", 0.9, 1.38, 10.8, 0.48, 20, teal, True)
    add_text(slide, "불용품 처리 실적 보고서", 0.9, 2.0, 11.2, 1.0, 34, navy, True)
    add_text(
        slide,
        f"분석 대상 기간  {analysis['start_date']} ~ {analysis['end_date']}",
        0.94, 3.18, 9.8, 0.42, 17, ink,
    )
    add_text(
        slide,
        f"작성일  {datetime.now():%Y년 %m월 %d일}    |    기준 기록 {analysis['kpis']['건수']:,}건",
        0.94, 3.72, 10.8, 0.35, 12, muted,
    )
    add_panel(slide, 0.9, 5.12, 11.4, 0.98)
    add_text(
        slide,
        "제공된 기록의 발생일·품목·수량·최종 처리 결과·금액을 분석했습니다. "
        "확인할 수 없는 원인은 단정하지 않고 후속 확인 항목으로 구분했습니다.",
        1.16, 5.37, 10.9, 0.52, 13, ink,
    )

    # Summary KPIs and observations
    slide = presentation.slides.add_slide(blank_layout)
    add_heading(slide, "종합 실적 및 주요 KPI", 2)
    kpis = analysis["kpis"]
    cards = [
        ("처리 기록", f"{kpis['건수']:,}건", teal),
        ("처리 수량", f"{kpis['수량']:,.0f}", blue),
        ("최종 금액 합계", f"{kpis['금액']:,.0f}", amber),
        ("재활용·매각 비중", f"{kpis['재활용비중']:.1f}%", teal),
    ]
    for index, (label, value, color) in enumerate(cards):
        x = 0.65 + index * 3.16
        add_panel(slide, x, 1.25, 2.9, 1.42)
        add_text(slide, label, x + 0.16, 1.5, 2.58, 0.3, 12, muted)
        add_text(slide, value, x + 0.16, 1.91, 2.58, 0.5, 23, color, True)
    add_panel(slide, 0.65, 3.0, 12.0, 3.5)
    add_text(slide, "종합 분석 의견", 0.92, 3.28, 11.4, 0.35, 17, navy, True)
    for index, note in enumerate(analysis["의견"][:5]):
        add_text(slide, f"• {note}", 0.98, 3.85 + index * 0.48, 11.25, 0.42, 12, ink)

    # Disposition breakdown
    slide = presentation.slides.add_slide(blank_layout)
    add_heading(slide, "최종 처리 결과 분석", 3)
    add_panel(slide, 0.65, 1.15, 7.35, 5.7)
    add_panel(slide, 8.22, 1.15, 4.43, 5.7)
    disposition = analysis["처리별"]
    if not disposition.empty:
        chart_data = CategoryChartData()
        chart_data.categories = disposition["처리결과"].astype(str).tolist()
        chart_data.add_series("처리 건수", disposition["건수"].astype(float).tolist())
        chart = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            Inches(0.95), Inches(1.65), Inches(6.75), Inches(4.6),
            chart_data,
        ).chart
        chart.has_legend = False
        chart.has_title = False
        chart.value_axis.has_major_gridlines = True
        chart.value_axis.tick_labels.font.name = "Malgun Gothic"
        chart.value_axis.tick_labels.font.size = PptPt(10)
        chart.category_axis.tick_labels.font.name = "Malgun Gothic"
        chart.category_axis.tick_labels.font.size = PptPt(11)
        series = chart.series[0]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = teal
        series.format.line.fill.background()
        for point in series.points:
            point.data_label.has_value = True
            point.data_label.font.name = "Malgun Gothic"
            point.data_label.font.size = PptPt(11)
    else:
        add_text(slide, "처리 결과 데이터가 없습니다.", 1.1, 3.0, 6.4, 0.5, 14, muted)
    add_text(slide, "처리 결과 요약", 8.52, 1.5, 3.85, 0.38, 16, navy, True)
    add_table(slide, disposition, 8.48, 2.05, 3.88, 3.3, max_rows=6)
    add_text(
        slide,
        f"재활용·매각 비중은 전체 {kpis['건수']:,}건 중 "
        f"{kpis['재활용비중']:.1f}%입니다.",
        8.55, 5.68, 3.75, 0.8, 12, ink,
    )

    # Time trend
    slide = presentation.slides.add_slide(blank_layout)
    add_heading(slide, "연도 및 월 실적 분석", 4)
    add_panel(slide, 0.65, 1.15, 8.15, 5.72)
    add_panel(slide, 9.02, 1.15, 3.63, 5.72)
    monthly = analysis["월별"]
    if not monthly.empty:
        pivot = monthly.pivot_table(
            index="월", columns="처리결과", values="건수", aggfunc="sum", fill_value=0
        )
        chart_data = CategoryChartData()
        chart_data.categories = pivot.index.astype(str).tolist()
        for result in pivot.columns:
            chart_data.add_series(str(result), pivot[result].astype(float).tolist())
        chart = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_STACKED,
            Inches(0.95), Inches(1.75), Inches(7.55), Inches(4.55),
            chart_data,
        ).chart
        chart.has_title = False
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        chart.legend.font.name = "Malgun Gothic"
        chart.legend.font.size = PptPt(9)
        chart.value_axis.has_major_gridlines = True
        chart.value_axis.tick_labels.font.name = "Malgun Gothic"
        chart.value_axis.tick_labels.font.size = PptPt(9)
        chart.category_axis.tick_labels.font.name = "Malgun Gothic"
        chart.category_axis.tick_labels.font.size = PptPt(8)
        for series, color in zip(chart.series, (teal, blue, amber, muted)):
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = color
            series.format.line.fill.background()
    else:
        add_text(slide, "월별 데이터가 없습니다.", 1.2, 3.0, 6.7, 0.5, 14, muted)
    add_text(slide, "연도별 집계", 9.32, 1.5, 3.0, 0.35, 15, navy, True)
    yearly = analysis["연도별"].copy()
    if not yearly.empty:
        yearly["연도"] = yearly["연도"].astype(str)
    add_table(slide, yearly, 9.3, 2.0, 3.05, 3.9, max_rows=8)
    add_text(slide, "월별 건수는 최종 처리 결과별 누적 표시입니다.", 9.33, 6.1, 2.98, 0.48, 10, muted)

    # Product analysis
    slide = presentation.slides.add_slide(blank_layout)
    add_heading(slide, "품목별 실적 분석", 5)
    add_panel(slide, 0.65, 1.15, 12.0, 5.72)
    add_text(slide, "최종 금액 상위 품목", 0.98, 1.45, 11.2, 0.38, 17, navy, True)
    add_table(slide, analysis["품목별"], 0.98, 2.0, 11.32, 3.8, max_rows=10)
    if not analysis["사유별"].empty:
        top_reason = analysis["사유별"].iloc[0]
        reason_text = (
            f"기록 건수가 가장 많은 발생 사유: {top_reason['발생사유']} "
            f"({int(top_reason['건수']):,}건)."
        )
    else:
        reason_text = "발생 사유 분석 데이터가 없습니다."
    add_text(slide, reason_text, 1.02, 6.05, 11.2, 0.45, 12, ink)

    # Checks and actions
    slide = presentation.slides.add_slide(blank_layout)
    add_heading(slide, "주요 확인 사항 및 후속 조치", 6)
    add_panel(slide, 0.65, 1.15, 5.88, 5.72)
    add_panel(slide, 6.78, 1.15, 5.88, 5.72)
    add_text(slide, "추가 확인이 필요한 사항", 0.98, 1.5, 5.15, 0.4, 17, navy, True)
    for index, item in enumerate(analysis["주요확인"]):
        add_text(slide, f"• {item}", 1.02, 2.1 + index * 0.83, 5.05, 0.7, 12, red if index == 0 and not analysis["validation"].empty else ink)
    add_text(slide, "개선방안 및 후속 조치", 7.1, 1.5, 5.15, 0.4, 17, navy, True)
    for index, item in enumerate(analysis["후속조치"]):
        add_text(slide, f"{index + 1}. {item}", 7.14, 2.1 + index * 0.83, 5.05, 0.7, 12, ink)
    add_text(
        slide,
        "본 자료는 선택된 분석 조건과 제공 데이터 기준이며, 자료에 없는 원인은 추정하지 않았습니다.",
        1.02, 6.12, 11.2, 0.4, 11, muted,
    )

    output = BytesIO()
    presentation.save(output)
    return output.getvalue()


def save_report_files(
    word_bytes: bytes,
    excel_bytes: bytes,
    output_dir: Path,
    powerpoint_bytes: bytes | None = None,
) -> tuple[Path, Path, Path | None]:
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = f"불용품_분석_{datetime.now():%Y%m%d_%H%M%S}"
    index = 0
    while True:
        suffix = "" if index == 0 else f"_{index:02d}"
        word_path = output_dir / f"{stem}{suffix}.docx"
        excel_path = output_dir / f"{stem}{suffix}.xlsx"
        powerpoint_path = output_dir / f"{stem}{suffix}.pptx"
        if (
            not word_path.exists()
            and not excel_path.exists()
            and (powerpoint_bytes is None or not powerpoint_path.exists())
        ):
            break
        index += 1
    word_path.write_bytes(word_bytes)
    excel_path.write_bytes(excel_bytes)
    if powerpoint_bytes is not None:
        powerpoint_path.write_bytes(powerpoint_bytes)
        return word_path, excel_path, powerpoint_path
    return word_path, excel_path, None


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
