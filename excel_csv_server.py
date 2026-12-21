# 패키지 버전 기준: fastmcp >= 3.x / 4.x (독립 패키지)
# (공식 mcp >= 2.3.x 사용 시: from mcp.server.mcpserver import MCPServer 로 교체)
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import json
import logging
from pathlib import Path
import sys
import time
from typing import Any, Callable, Literal, TypeVar
import pandas as pd
from fastmcp import FastMCP
from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator
# from mcp.server.mcpserver import MCPServer

# 1. 접근을 허용할 내 PC의 특정 폴더 경로 지정 (폴더가 없으면 현재 프로젝트 폴더 사용)
DEFAULT_DATA_DIR = Path(r"C:\Users\User\Documents\data")
ALLOWED_DIR = (DEFAULT_DATA_DIR if DEFAULT_DATA_DIR.exists() else Path(__file__).parent).resolve()
SUPPORTED_EXTS = {".csv", ".xlsx", ".xls"}

# 2. 실무 방어 설정 (타임아웃 / 재시도 / 로그)
DEFAULT_TIMEOUT_SECONDS = 5.0
MAX_RETRIES = 2
RETRY_BACKOFF_SECONDS = 0.5
LOG_DIR = Path(__file__).parent / "logs"
LOG_FILE = LOG_DIR / "app.log"

T = TypeVar("T")


def _setup_logger() -> logging.Logger:
    """콘솔(stderr)과 logs/app.log에 동시 기록하는 로거를 구성합니다."""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    app_logger = logging.getLogger("my_mcp_data")
    app_logger.setLevel(logging.INFO)
    app_logger.propagate = False

    if not app_logger.handlers:
        formatter = logging.Formatter(
            "%(asctime)s | %(levelname)s | %(name)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )
        # MCP stdio 통신은 stdout을 사용하므로 콘솔 로그는 반드시 stderr로 출력
        console_handler = logging.StreamHandler(sys.stderr)
        console_handler.setFormatter(formatter)

        file_handler = logging.FileHandler(LOG_FILE, encoding="utf-8")
        file_handler.setFormatter(formatter)

        app_logger.addHandler(console_handler)
        app_logger.addHandler(file_handler)

    return app_logger


logger = _setup_logger()

mcp = FastMCP("LocalExcelCsvAnalyzer")
# mcp = mcpserver("LocalExcelCsvAnalyzer")


class ToolResponse(BaseModel):
    """MCP 도구 공통 응답 포맷"""
    status: Literal["success", "error"]
    data: dict[str, Any] | None = None
    error_message: str | None = None


def _execute_with_retry(
    operation: Callable[[], T],
    *,
    operation_name: str,
    timeout_seconds: float = DEFAULT_TIMEOUT_SECONDS,
    max_retries: int = MAX_RETRIES,
) -> T:
    """타임아웃(기본 5초)과 최대 2회 재시도를 적용해 데이터 조회 작업을 실행합니다."""
    if timeout_seconds <= 0:
        raise ValueError("timeout_seconds는 0보다 커야 합니다.")

    total_attempts = max_retries + 1
    non_retryable = (FileNotFoundError, ValueError, KeyError)
    retryable = (TimeoutError, PermissionError, ConnectionError, OSError)

    for attempt in range(1, total_attempts + 1):
        executor = ThreadPoolExecutor(max_workers=1)
        future = executor.submit(operation)
        try:
            return future.result(timeout=timeout_seconds)
        except non_retryable:
            # 파일 없음·입력값 오류 등은 재시도해도 해결되지 않으므로 즉시 실패
            raise
        except retryable as exc:
            exc_type = type(exc).__name__
            if isinstance(exc, TimeoutError):
                err_msg = f"{operation_name} 타임아웃 ({timeout_seconds}초 초과)"
                exc_to_raise: Exception = TimeoutError(
                    f"{err_msg} - 최대 재시도({max_retries}회) 후 실패했습니다."
                )
            else:
                err_msg = str(exc)
                exc_to_raise = exc

            if attempt < total_attempts:
                logger.warning(
                    "[%s] 시도 %d/%d 실패 | type=%s | message=%s -> %.1f초 후 재시도 (%d/%d)",
                    operation_name,
                    attempt,
                    total_attempts,
                    exc_type,
                    err_msg,
                    RETRY_BACKOFF_SECONDS,
                    attempt,
                    max_retries,
                )
                time.sleep(RETRY_BACKOFF_SECONDS)
            else:
                raise exc_to_raise from exc
        finally:
            executor.shutdown(wait=False, cancel_futures=True)

    raise RuntimeError(f"{operation_name} 실행에 실패했습니다.")


def _handle_tool_error(tool_name: str, exc: Exception) -> ToolResponse:
    """예외 원인을 콘솔과 logs/app.log에 기록하고 고정 오류 JSON(폴백)을 반환합니다."""
    exc_type = type(exc).__name__
    exc_msg = str(exc) or "상세 오류 메시지가 없습니다."
    logger.error("[%s] 예외 발생 | type=%s | message=%s", tool_name, exc_type, exc_msg)
    return ToolResponse(
        status="error",
        data=None,
        error_message=f"[{exc_type}] {exc_msg}",
    )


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
def search_data_files(
    keyword: str = "",
    timeout_seconds: float = DEFAULT_TIMEOUT_SECONDS,
) -> ToolResponse:
    """허용된 로컬 폴더 및 하위 폴더에서 Excel/CSV 파일을 검색합니다.

    Args:
        keyword: 파일명에 포함될 검색어 (비워두면 전체 목록 반환)
        timeout_seconds: 파일 탐색 타임아웃(초, 기본 5초)
    """
    try:
        if not ALLOWED_DIR.exists():
            raise FileNotFoundError(f"폴더가 존재하지 않습니다: {ALLOWED_DIR}")

        kw = keyword.lower().strip()
        ignored_dirs = {".venv", ".git", "__pycache__", "logs"}

        def _scan() -> list[dict[str, Any]]:
            found = []
            for file_path in ALLOWED_DIR.rglob("*"):
                if any(part in ignored_dirs for part in file_path.relative_to(ALLOWED_DIR).parts):
                    continue
                if file_path.is_file() and file_path.suffix.lower() in SUPPORTED_EXTS:
                    if kw and kw not in file_path.name.lower():
                        continue
                    stat = file_path.stat()
                    found.append({
                        "relative_path": str(file_path.relative_to(ALLOWED_DIR)),
                        "size_kb": round(stat.st_size / 1024, 2),
                        "modified_at": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                    })
            return found

        results = _execute_with_retry(
            _scan,
            operation_name="search_data_files",
            timeout_seconds=timeout_seconds,
        )
        return ToolResponse(
            status="success",
            data={"count": len(results), "files": results},
            error_message=None,
        )
    except Exception as exc:
        return _handle_tool_error("search_data_files", exc)


@mcp.tool()
def inspect_data_file(
    relative_path: str,
    sheet_name: str | None = None,
    preview_rows: int = 5,
    timeout_seconds: float = DEFAULT_TIMEOUT_SECONDS,
) -> ToolResponse:
    """지정한 Excel 또는 CSV 파일의 구조, 컬럼 정보, 결측치, 상위 행을 조회합니다.

    Args:
        relative_path: search_data_files에서 확인한 상대 경로
        sheet_name: Excel 파일인 경우 조회할 시트명 (미지정 시 첫 번째 시트)
        preview_rows: 미리보기 행 개수 (기본 5행, 최대 20행)
        timeout_seconds: 데이터 조회 타임아웃(초, 기본 5초)
    """
    try:
        path = _resolve_safe_path(relative_path)

        def _load_meta_and_df() -> tuple[list[str], pd.DataFrame]:
            sheets = pd.ExcelFile(path).sheet_names if path.suffix.lower() != ".csv" else []
            df = _load_dataframe(path, sheet_name=sheet_name)
            return sheets, df

        sheets, df = _execute_with_retry(
            _load_meta_and_df,
            operation_name=f"inspect_data_file({relative_path})",
            timeout_seconds=timeout_seconds,
        )

        limit = max(1, min(preview_rows, 20))
        preview = json.loads(
            df.head(limit).to_json(orient="records", force_ascii=False, date_format="iso")
        )

        return ToolResponse(
            status="success",
            data={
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
            },
            error_message=None,
        )
    except Exception as exc:
        return _handle_tool_error("inspect_data_file", exc)


class AnalyzeDataInput(BaseModel):
    """analyze_data 도구 입력 스키마"""
    model_config = ConfigDict(extra="forbid")

    relative_path: str = Field(..., min_length=1, description="분석할 파일의 상대 경로 (필수)")
    group_by: str | None = Field(default=None, min_length=1, description="그룹화할 기준 컬럼명 (예: '연령대', '성별')")
    target_col: str | None = Field(default=None, min_length=1, description="집계할 숫자 컬럼명 (예: '결제금액', '구매수량')")
    sheet_name: str | None = Field(default=None, min_length=1, description="Excel 시트명 (선택)")
    timeout_seconds: float = Field(
        default=DEFAULT_TIMEOUT_SECONDS,
        gt=0,
        le=60,
        description="데이터 조회 타임아웃(초, 기본 5초)",
    )

    @field_validator("relative_path")
    @classmethod
    def validate_relative_path(cls, value: str) -> str:
        stripped = value.strip()
        if not stripped:
            raise ValueError("relative_path는 공백만 입력할 수 없습니다.")
        return stripped

    @model_validator(mode="after")
    def validate_group_pair(self) -> "AnalyzeDataInput":
        if bool(self.group_by) != bool(self.target_col):
            raise ValueError("group_by와 target_col은 함께 지정해야 합니다.")
        return self


@mcp.tool()
def analyze_data(params: AnalyzeDataInput) -> ToolResponse:
    """Excel/CSV 데이터의 기본 통계 요약 또는 특정 컬럼 기준 그룹 집계를 수행합니다."""
    try:
        path = _resolve_safe_path(params.relative_path)
        df = _execute_with_retry(
            lambda: _load_dataframe(path, sheet_name=params.sheet_name),
            operation_name=f"analyze_data({params.relative_path})",
            timeout_seconds=params.timeout_seconds,
        )

        # 그룹 집계 요청 시
        if params.group_by and params.target_col:
            if params.group_by not in df.columns or params.target_col not in df.columns:
                raise KeyError(
                    f"컬럼을 찾을 수 없습니다. 사용 가능한 컬럼: {list(df.columns)}"
                )
            grouped = (
                df.groupby(params.group_by, dropna=False)[params.target_col]
                .agg(["count", "sum", "mean", "min", "max"])
                .reset_index()
            )
            return ToolResponse(
                status="success",
                data={
                    "mode": "group_aggregation",
                    "group_by": params.group_by,
                    "target_col": params.target_col,
                    "result": json.loads(grouped.to_json(orient="records", force_ascii=False)),
                },
                error_message=None,
            )

        # 기본 수치형 통계 요약
        numeric_df = df.select_dtypes(include="number")
        if numeric_df.empty:
            raise ValueError(f"수치형 컬럼이 없습니다. 사용 가능한 컬럼: {list(df.columns)}")

        summary = json.loads(numeric_df.describe().round(2).to_json(force_ascii=False))
        return ToolResponse(
            status="success",
            data={
                "mode": "numeric_summary",
                "summary": summary,
            },
            error_message=None,
        )
    except Exception as exc:
        return _handle_tool_error("analyze_data", exc)


if __name__ == "__main__":
    # Gemini CLI 로컬 연동용 stdio 실행
    mcp.run(transport="stdio")