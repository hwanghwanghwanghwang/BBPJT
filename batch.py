from __future__ import annotations

from datetime import datetime
import os
from pathlib import Path
import sys

from inventory_report import (
    build_analysis,
    create_excel_report,
    create_powerpoint_report,
    create_word_report,
    save_report_files,
)
from inventory_service import WorkbookDataError, load_workbooks


ROOT = Path(__file__).resolve().parent
INPUT_DIR = Path(os.environ.get("INVENTORY_BATCH_INPUT", ROOT / "input")).expanduser()
OUTPUT_DIR = ROOT / "output"
TEMPLATE = ROOT / "templates" / "company_report_template.docx"


def run_batch() -> int:
    INPUT_DIR.mkdir(exist_ok=True)
    OUTPUT_DIR.mkdir(exist_ok=True)
    sources = sorted(
        path for path in INPUT_DIR.iterdir()
        if path.is_file() and path.suffix.lower() in {".xlsx", ".xlsm"}
        and not path.name.startswith("~$")
    )
    if not sources:
        print(f"[안내] input 폴더에 처리할 Excel 파일이 없습니다: {INPUT_DIR}")
        return 1

    frames = []
    issues = []
    for path in sources:
        try:
            loaded, validation = load_workbooks([path])
            frames.extend(loaded)
            if not validation.empty:
                issues.append(validation)
            print(f"[완료] 읽기: {path.name}")
        except WorkbookDataError as exc:
            print(f"[오류] {path.name}: {exc}")
        except Exception as exc:
            print(f"[오류] {path.name}: 처리 중 예기치 않은 오류 - {exc}")

    if not frames:
        print("[오류] 분석할 수 있는 정상 데이터가 없습니다.")
        return 1

    import pandas as pd

    records = pd.concat(frames, ignore_index=True)
    validation = pd.concat(issues, ignore_index=True) if issues else pd.DataFrame(
        columns=["파일", "행", "구분", "내용"]
    )
    # Deduplicate across separate workbooks as well as within each workbook.
    from inventory_service import DEDUP_COLUMNS

    duplicates = records.duplicated(subset=DEDUP_COLUMNS, keep="first")
    for _, row in records.loc[duplicates].iterrows():
        validation.loc[len(validation)] = [
            row["_파일명"], int(row["_원본행"]), "중복 제외",
            "다른 입력 파일에서 같은 처리 기록을 확인해 집계에서 제외했습니다.",
        ]
    records = records.loc[~duplicates].reset_index(drop=True)
    first_date = records["발생일자"].min().date()
    last_date = records["발생일자"].max().date()
    analysis = build_analysis(records, validation, first_date, last_date)

    word_bytes = create_word_report(analysis, TEMPLATE)
    excel_bytes = create_excel_report(analysis)
    powerpoint_bytes = create_powerpoint_report(analysis)
    word_path, excel_path, powerpoint_path = save_report_files(
        word_bytes, excel_bytes, OUTPUT_DIR, powerpoint_bytes
    )
    print(f"[완료] 분석 데이터: {analysis['kpis']['건수']:,}건, 중복/오류 확인 {len(validation):,}건")
    print(f"[완료] Word 보고서: {word_path}")
    print(f"[완료] Excel 분석 자료: {excel_path}")
    print(f"[완료] PowerPoint 보고서: {powerpoint_path}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(run_batch())
    except Exception as exc:
        print(f"[오류] 일괄 처리를 완료하지 못했습니다: {exc}")
        raise SystemExit(1)
