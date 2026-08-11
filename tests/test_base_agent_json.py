# -*- coding: utf-8 -*-
"""BaseAgent JSON 추출/복구 테스트 (API 키 불필요 — 순수 함수)."""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.agents.base_agent import BaseAgent  # noqa: E402


def _agent():
    """__init__(API 키 요구) 우회한 인스턴스."""
    return object.__new__(ConcreteAgent)


class ConcreteAgent(BaseAgent):
    async def execute(self, input_data, progress_callback=None):
        return None


def test_extract_json_code_block():
    a = _agent()
    assert a._extract_json('```json\n{"a": 1}\n```') == {"a": 1}


def test_extract_json_bare_braces():
    a = _agent()
    assert a._extract_json('앞말 {"a": [1, 2]} 뒷말') == {"a": [1, 2]}


def test_extract_json_truncated_recovers():
    """max_tokens 절단 시나리오 — 잘린 응답에서 완결 슬라이드까지 복구."""
    a = _agent()
    truncated = '''```json
{"slides": [
  {"title": "슬라이드 1", "body": "완결된 내용"},
  {"title": "슬라이드 2", "body": "여기서 잘'''
    result = a._extract_json(truncated)
    assert isinstance(result, dict)
    assert "slides" in result
    assert result["slides"][0]["title"] == "슬라이드 1"


def test_repair_complete_json_passthrough():
    r = BaseAgent._repair_truncated_json('{"x": {"y": [1, 2]}}')
    assert r == {"x": {"y": [1, 2]}}


def test_repair_no_json_returns_none():
    assert BaseAgent._repair_truncated_json("JSON 없음") is None


def test_extract_json_total_failure_returns_empty():
    a = _agent()
    assert a._extract_json("그냥 텍스트") == {}
