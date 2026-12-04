from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any, Iterable

import pandas as pd


HEADER_ALIASES = {
    "발생일자": {"발생날짜", "발생일자", "발생일", "발생일시"},
    "호기": {"호기", "설비", "설비번호"},
    "품목코드": {"code", "품목코드", "자산코드"},
    "품목": {"품목", "품명", "자산명"},
    "규격": {"규격", "사양"},
    "구매처": {"구매처", "공급처", "거래처"},
    "수량": {"수량", "수량(개)", "처리수량"},
    "단위": {"단위", "단가"},
    "발생사유": {"발생사유", "사유", "불용사유"},
    "처리결과": {"최종폐기및활용", "최종처리", "최종처리결과", "처리결과"},
    "최종금액": {"최종금액", "처리금액", "금액"},
    "관리번호": {"no", "번호", "관리번호"},
}
REQUIRED = {"발생일자", "품목", "수량", "처리결과", "최종금액"}
CANONICAL_ORDER = [
    "발생일자", "호기", "품목코드", "품목", "규격", "구매처", "수량", "단위",
    "발생사유", "사유상세", "처리결과", "최종금액",
]
DEDUP_COLUMNS = [
    "발생일자", "호기", "품목코드", "품목", "규격", "구매처", "수량", "단위",
    "발생사유", "사유상세", "처리결과", "최종금액",
]


class WorkbookDataError(ValueError):
    """Raised when an uploaded workbook cannot be interpreted as inventory data."""


def _header_key(value: Any) -> str:
    if pd.isna(value):
        return ""
    return "".join(str(value).strip().lower().split()).replace("_", "")


def _read_source(source: Any) -> tuple[str, bytes]:
    name = getattr(source, "name", None) or getattr(source, "filename", None)
    if isinstance(source, (str, Path)):
        path = Path(source)
        return path.name, path.read_bytes()
    if hasattr(source, "getvalue"):
        return str(name or "업로드파일.xlsx"), source.getvalue()
    if hasattr(source, "read"):
        if hasattr(source, "seek"):
            source.seek(0)
        content = source.read()
        if hasattr(source, "seek"):
            source.seek(0)
        return str(name or "업로드파일.xlsx"), content
    raise WorkbookDataError("지원하지 않는 파일 입력입니다.")


def _choose_sheet(content: bytes, filename: str) -> tuple[pd.DataFrame, int]:
    try:
        excel = pd.ExcelFile(BytesIO(content))
    except Exception as exc:
        raise WorkbookDataError(f"{filename}: Excel 파일을 열 수 없습니다.") from exc

    best: tuple[int, pd.DataFrame, int] | None = None
    for sheet_name in excel.sheet_names:
        try:
            probe = pd.read_excel(excel, sheet_name=sheet_name, header=None, nrows=40, dtype=object)
        except Exception:
            continue
        for row_index, row in probe.iterrows():
            keys = {_header_key(value) for value in row.tolist() if not pd.isna(value)}
            found = set()
            for canonical, aliases in HEADER_ALIASES.items():
                if keys.intersection({_header_key(alias) for alias in aliases}):
                    found.add(canonical)
            score = len(found.intersection(REQUIRED))
            if best is None or score > best[0]:
                best = (score, sheet_name, int(row_index))
    if best is None or best[0] != len(REQUIRED):
        required = ", ".join(sorted(REQUIRED))
        raise WorkbookDataError(f"{filename}: 필요한 열을 찾지 못했습니다 ({required}).")
    _, sheet_name, header_row = best
    try:
        frame = pd.read_excel(
            excel,
            sheet_name=sheet_name,
            header=header_row,
            dtype=object,
        )
    except Exception as exc:
        raise WorkbookDataError(f"{filename}: 데이터 시트를 읽지 못했습니다.") from exc
    return frame, header_row + 2


def _canonicalize(frame: pd.DataFrame) -> pd.DataFrame:
    columns = list(frame.columns)
    mapped: dict[Any, str] = {}
    for column in columns:
        key = _header_key(column)
        for canonical, aliases in HEADER_ALIASES.items():
            if key in {_header_key(alias) for alias in aliases}:
                mapped[column] = canonical
                break

    # Keep an unlabeled detail column only when it sits between the reason
    # and final-disposition headers in the source workbook.
    reason_col = next((c for c, name in mapped.items() if name == "발생사유"), None)
    disposition_col = next((c for c, name in mapped.items() if name == "처리결과"), None)
    if reason_col is not None and disposition_col is not None:
        start, end = columns.index(reason_col), columns.index(disposition_col)
        for column in columns[start + 1 : end]:
            if column not in mapped and str(column).startswith("Unnamed:"):
                mapped[column] = "사유상세"
                break

    result = frame.rename(columns=mapped).copy()
    result = result.loc[:, ~result.columns.duplicated()]
    for column in CANONICAL_ORDER:
        if column not in result.columns:
            result[column] = pd.NA
    return result[CANONICAL_ORDER]


def load_workbooks(sources: Iterable[Any]) -> tuple[list[pd.DataFrame], pd.DataFrame]:
    frames: list[pd.DataFrame] = []
    issues: list[dict[str, Any]] = []
    for source in sources:
        try:
            filename, content = _read_source(source)
            frame, first_data_row = _choose_sheet(content, filename)
        except WorkbookDataError as exc:
            filename = getattr(source, "name", None) or getattr(source, "filename", None) or "업로드파일"
            issues.append({"파일": str(filename), "행": "", "구분": "파일 오류", "내용": str(exc)})
            continue
        frame = _canonicalize(frame)
        frame["발생일자"] = pd.to_datetime(frame["발생일자"], errors="coerce")
        for column in ("수량", "최종금액"):
            frame[column] = pd.to_numeric(
                frame[column].astype(str).str.replace(",", "", regex=False).str.strip(),
                errors="coerce",
            )
        for column in CANONICAL_ORDER:
            if column not in {"발생일자", "수량", "최종금액"}:
                frame[column] = frame[column].map(
                    lambda value: pd.NA if pd.isna(value) or str(value).strip() == "" else str(value).strip()
                )
        frame["_파일명"] = filename
        frame["_원본행"] = range(first_data_row, first_data_row + len(frame))
        blank = frame[CANONICAL_ORDER].isna().all(axis=1)
        frame = frame.loc[~blank].copy()
        if frame.empty:
            issues.append({"파일": filename, "행": "", "구분": "데이터 없음", "내용": "헤더 아래에 데이터가 없습니다."})
            continue

        invalid_date = frame["발생일자"].isna()
        invalid_required = frame[["품목", "수량", "처리결과", "최종금액"]].isna().any(axis=1)
        for idx in frame.index[invalid_date | invalid_required]:
            missing = []
            if invalid_date.loc[idx]:
                missing.append("발생일자")
            missing.extend(
                col for col in ("품목", "수량", "처리결과", "최종금액")
                if pd.isna(frame.at[idx, col])
            )
            issues.append(
                {
                    "파일": filename,
                    "행": int(frame.at[idx, "_원본행"]),
                    "구분": "필수값 오류",
                    "내용": f"누락 또는 숫자/날짜 변환 불가: {', '.join(missing)}",
                }
            )
        valid = frame.loc[~(invalid_date | invalid_required)].copy()
        frames.append(valid)

    if not frames:
        return [], pd.DataFrame(issues, columns=["파일", "행", "구분", "내용"])

    combined = pd.concat(frames, ignore_index=True)
    # Exact business-record duplicates are excluded to avoid inflating totals;
    # the source row is retained in the validation log for traceability.
    duplicate_mask = combined.duplicated(subset=DEDUP_COLUMNS, keep="first")
    for _, row in combined.loc[duplicate_mask].iterrows():
        issues.append(
            {
                "파일": row["_파일명"],
                "행": int(row["_원본행"]),
                "구분": "중복 제외",
                "내용": "동일한 불용품 처리 기록이 이미 포함되어 집계에서 제외했습니다.",
            }
        )
    combined = combined.loc[~duplicate_mask].copy()
    return [combined.reset_index(drop=True)], pd.DataFrame(issues, columns=["파일", "행", "구분", "내용"])
