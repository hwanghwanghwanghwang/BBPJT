from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parent
TARGET = ROOT / "templates" / "company_report_template.docx"


def create_template() -> Path:
    TARGET.parent.mkdir(parents=True, exist_ok=True)
    document = Document()
    section = document.sections[0]
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.65)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    normal = document.styles["Normal"]
    normal.font.name = "맑은 고딕"
    normal.font.size = Pt(9)
    normal.font.color.rgb = RGBColor(35, 51, 72)
    for style_name in ("Heading 1", "Heading 2"):
        style = document.styles[style_name]
        style.font.name = "맑은 고딕"
        style.font.color.rgb = RGBColor(24, 50, 79)

    header = section.header.paragraphs[0]
    header.text = "업무 실적 분석  |  불용품 관리"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    header.runs[0].font.name = "맑은 고딕"
    header.runs[0].font.size = Pt(8)
    header.runs[0].font.color.rgb = RGBColor(90, 107, 128)

    title = document.add_paragraph("{{TITLE}}", style="Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.runs[0].font.name = "맑은 고딕"
    title.runs[0].font.color.rgb = RGBColor(24, 50, 79)

    meta = document.add_table(rows=2, cols=2)
    meta.style = "Light Shading Accent 1"
    meta.cell(0, 0).text = "작성일"
    meta.cell(0, 1).text = "{{GENERATED_AT}}"
    meta.cell(1, 0).text = "분석 대상 기간"
    meta.cell(1, 1).text = "{{PERIOD}}"

    document.add_heading("분석 개요", level=1)
    document.add_paragraph("{{OVERVIEW}}")

    document.add_heading("종합 실적 및 주요 KPI 요약", level=1)
    kpi = document.add_table(rows=2, cols=4)
    kpi.style = "Light Shading Accent 1"
    for index, label in enumerate(("처리 기록", "처리 수량", "최종 금액 합계", "재활용·매각 비중")):
        kpi.cell(0, index).text = label
    for index, marker in enumerate(("{{TOTAL_RECORDS}}", "{{TOTAL_QUANTITY}}", "{{TOTAL_AMOUNT}}", "{{RECYCLING_RATE}}")):
        kpi.cell(1, index).text = marker

    document.add_heading("연도 및 월 실적 분석", level=1)
    document.add_paragraph("연도별 처리 결과")
    document.add_paragraph("{{YEAR_TABLE}}")
    document.add_paragraph("월별 처리 결과")
    document.add_paragraph("{{MONTHLY_TABLE}}")
    document.add_paragraph("주요 시각화")
    document.add_paragraph("{{CHART}}")

    document.add_heading("품목별 실적 분석", level=1)
    document.add_paragraph("{{ITEM_TABLE}}")

    document.add_heading("주요 문제점 및 확인 사항", level=1)
    document.add_paragraph("{{CHECKS}}")
    document.add_paragraph("데이터 검증 내역")
    document.add_paragraph("{{ISSUES_TABLE}}")

    document.add_heading("종합 분석 의견", level=1)
    document.add_paragraph("{{OPINION}}")

    document.add_heading("개선방안 및 후속 조치", level=1)
    document.add_paragraph("{{ACTIONS}}")

    footer = section.footer.paragraphs[0]
    footer.text = "내부 업무 참고용  ·  분석은 제공 자료와 선택 조건 기준"
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.runs[0].font.name = "맑은 고딕"
    footer.runs[0].font.size = Pt(8)
    footer.runs[0].font.color.rgb = RGBColor(90, 107, 128)

    document.save(TARGET)
    return TARGET


if __name__ == "__main__":
    print(f"Word 양식을 만들었습니다: {create_template()}")
