import sys
from pathlib import Path

import pytest
from pydantic import ValidationError

# 프로젝트 루트를 import 경로에 추가
ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

import excel_csv_server as server
from excel_csv_server import AnalyzeDataInput, analyze_data


def test_analyze_data_returns_ok_with_expected_fields(tmp_path, monkeypatch):
    """1. 정상 조회 시 status == 'ok'와 기대 필드 존재 여부 확인"""
    csv_file = tmp_path / "sales.csv"
    csv_file.write_text(
        "연령대,결제금액\n20대,50000\n20대,70000\n30대,30000\n",
        encoding="utf-8-sig",
    )
    monkeypatch.setattr(server, "ALLOWED_DIR", tmp_path.resolve())

    result = analyze_data(
        AnalyzeDataInput(
            relative_path="sales.csv",
            group_by="연령대",
            target_col="결제금액",
        )
    )

    assert result.status == "ok"
    assert result.error_message is None
    assert result.data is not None
    assert result.data["mode"] == "group_aggregation"
    assert result.data["group_by"] == "연령대"
    assert result.data["target_col"] == "결제금액"
    assert isinstance(result.data["result"], list)
    assert len(result.data["result"]) == 2


def test_analyze_data_validation_error_on_invalid_input():
    """2. 잘못된 입력값(타입 오류·필수값 누락) 검증 실패 확인"""
    with pytest.raises(ValidationError) as type_err:
        AnalyzeDataInput.model_validate({"relative_path": 12345})
    assert "string_type" in str(type_err.value)

    with pytest.raises(ValidationError) as missing_err:
        AnalyzeDataInput.model_validate({})
    assert "missing" in str(missing_err.value)


def test_analyze_data_returns_error_on_internal_exception(tmp_path, monkeypatch):
    """3. 내부 예외 발생 시 서버가 안 죽고 status == 'error'를 반환하는지 확인"""
    csv_file = tmp_path / "sales.csv"
    csv_file.write_text("연령대,결제금액\n20대,50000\n", encoding="utf-8-sig")
    monkeypatch.setattr(server, "ALLOWED_DIR", tmp_path.resolve())

    def _boom(*args, **kwargs):
        raise RuntimeError("외부 데이터 소스 연결 실패")

    monkeypatch.setattr(server, "_load_dataframe", _boom)

    result = analyze_data(AnalyzeDataInput(relative_path="sales.csv"))

    assert result.status == "error"
    assert result.data is None
    assert result.error_message is not None
    assert "RuntimeError" in result.error_message
    assert "외부 데이터 소스 연결 실패" in result.error_message
