# 패키지 버전 기준: fastmcp >= 3.x / 4.x (독립 패키지)
# (공식 mcp >= 2.3.x 사용 시: from mcp.server.mcpserver import MCPServer 로 교체)
from pathlib import Path
from datetime import datetime
import json
import pandas as pd
from fastmcp import FastMCP
# from mcp.server.mcpserver import MCPServer

# 1. 접근을 허용할 내 PC의 특정 폴더 경로 지정 (본인 환경에 맞게 수정)
ALLOWED_DIR = Path(r"C:\Users\사용자이름\Documents\data").resolve()
SUPPORTED_EXTS = {".csv", ".xlsx", ".xls"}

mcp = FastMCP("LocalExcelCsvAnalyzer")
# mcp = mcpserver("LocalExcelCsvAnalyzer")


def _resolve_safe_path(relative_path: str) -> Path:
    """허용된 폴더(ALLOWED_DIR) 내부 경로인지 검증합니다."""
    target = (ALLOWED_DIR / relative_path).resolve()
    if not target.is_relative_to(ALLOWED_DIR):
        raise ValueError(f"접근 권한 없음: 허용된 폴더({ALLOWED_DIR}) 외부 경로입니다.")
    if not target.exists() or not target.is_file():
        raise FileNotFoundError(f"파일을 찾을 수 없습니다: {relative_path}")
    if target.suffix.lower() not in SUPPORTED_EXTS:
        raise ValueError(f"지원하지 않는 파일 형식입니다: {target.suffix}")
    return target


def _load_dataframe(path: Path, sheet_name: str | None = None) -> pd.DataFrame:
    """CSV(한글 인코딩 자동 감지) 또는 Excel 파일을 DataFrame으로 로드합니다."""
    ext = path.suffix.lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "cp949", "euc-kr", "utf-8"):
            try:
                return pd.read_csv(path, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError("CSV 인코딩을 판별할 수 없습니다.")
    else:
        return pd.read_excel(path, sheet_name=sheet_name or 0)


@mcp.tool()
def search_data_files(keyword: str = "") -> list[dict]:
    """허용된 로컬 폴더 및 하위 폴더에서 Excel/CSV 파일을 검색합니다.

    Args:
        keyword: 파일명에 포함될 검색어 (비워두면 전체 목록 반환)
    """
    if not ALLOWED_DIR.exists():
        return [{"error": f"폴더가 존재하지 않습니다: {ALLOWED_DIR}"}]

    results = []
    kw = keyword.lower().strip()

    for file_path in ALLOWED_DIR.rglob("*"):
        if file_path.is_file() and file_path.suffix.lower() in SUPPORTED_EXTS:
            if kw and kw not in file_path.name.lower():
                continue
            stat = file_path.stat()
            results.append({
                "relative_path": str(file_path.relative_to(ALLOWED_DIR)),
                "size_kb": round(stat.st_size / 1024, 2),
                "modified_at": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            })

    return results


@mcp.tool()
def inspect_data_file(
    relative_path: str,
    sheet_name: str | None = None,
    preview_rows: int = 5,
) -> dict:
    """지정한 Excel 또는 CSV 파일의 구조, 컬럼 정보, 결측치, 상위 행을 조회합니다.

    Args:
        relative_path: search_data_files에서 확인한 상대 경로
        sheet_name: Excel 파일인 경우 조회할 시트명 (미지정 시 첫 번째 시트)
        preview_rows: 미리보기 행 개수 (기본 5행, 최대 20행)
    """
    path = _resolve_safe_path(relative_path)
    sheets = pd.ExcelFile(path).sheet_names if path.suffix.lower() != ".csv" else []
    df = _load_dataframe(path, sheet_name=sheet_name)

    limit = max(1, min(preview_rows, 20))
    preview = json.loads(
        df.head(limit).to_json(orient="records", force_ascii=False, date_format="iso")
    )

    return {
        "file": relative_path,
        "sheets": sheets,
        "row_count": int(len(df)),
        "column_count": int(len(df.columns)),
        "columns": [
            {
                "name": str(col),
                "dtype": str(df[col].dtype),
                "null_count": int(df[col].isna().sum()),
            }
            for col in df.columns
        ],
        "preview": preview,
    }


@mcp.tool()
def analyze_data(
    relative_path: str,
    group_by: str | None = None,
    target_col: str | None = None,
    sheet_name: str | None = None,
) -> dict:
    """Excel/CSV 데이터의 기본 통계 요약 또는 특정 컬럼 기준 그룹 집계를 수행합니다.

    Args:
        relative_path: 분석할 파일의 상대 경로
        group_by: 그룹화할 기준 컬럼명 (예: '부서', '월', '카테고리')
        target_col: 집계할 숫자 컬럼명 (예: '매출액', '수량')
        sheet_name: Excel 시트명 (선택)
    """
    path = _resolve_safe_path(relative_path)
    df = _load_dataframe(path, sheet_name=sheet_name)

    # 그룹 집계 요청 시
    if group_by and target_col:
        if group_by not in df.columns or target_col not in df.columns:
            return {
                "error": f"컬럼을 찾을 수 없습니다. 사용 가능한 컬럼: {list(df.columns)}"
            }
        grouped = (
            df.groupby(group_by, dropna=False)[target_col]
            .agg(["count", "sum", "mean", "min", "max"])
            .reset_index()
        )
        return {
            "mode": "group_aggregation",
            "group_by": group_by,
            "target_col": target_col,
            "result": json.loads(grouped.to_json(orient="records", force_ascii=False)),
        }

    # 기본 수치형 통계 요약
    numeric_df = df.select_dtypes(include="number")
    if numeric_df.empty:
        return {"message": "수치형 컬럼이 없습니다.", "columns": list(df.columns)}

    summary = json.loads(numeric_df.describe().round(2).to_json(force_ascii=False))
    return {
        "mode": "numeric_summary",
        "summary": summary,
    }


if __name__ == "__main__":
    # Gemini CLI 로컬 연동용 stdio 실행
    mcp.run(transport="stdio")