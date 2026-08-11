"""Claude 기반 에이전트 추상 클래스"""

import asyncio
import json
import re
from abc import ABC, abstractmethod
from pathlib import Path
from typing import Any, Callable, Dict, Optional

import anthropic

from ..utils.logger import get_logger
from config.settings import get_settings

logger = get_logger("agent")


class BaseAgent(ABC):
    """Claude 기반 에이전트 추상 클래스"""

    def __init__(
        self,
        api_key: Optional[str] = None,
        model: Optional[str] = None,
    ):
        settings = get_settings()
        self.api_key = api_key or settings.anthropic_api_key
        self.model = model or settings.claude_model
        self.client = anthropic.Anthropic(api_key=self.api_key)
        self.prompts_dir = settings.prompts_dir

    @abstractmethod
    async def execute(
        self,
        input_data: Dict[str, Any],
        progress_callback: Optional[Callable] = None,
    ) -> Any:
        """에이전트 실행"""
        pass

    def _call_claude(
        self,
        system_prompt: str,
        user_message: str,
        max_tokens: int = 4096,
    ) -> str:
        """
        Claude API 호출

        Args:
            system_prompt: 시스템 프롬프트
            user_message: 사용자 메시지
            max_tokens: 최대 토큰 수

        Returns:
            Claude 응답 텍스트
        """
        logger.debug(f"Claude API 호출 (model: {self.model})")

        try:
            message = self.client.messages.create(
                model=self.model,
                max_tokens=max_tokens,
                system=system_prompt,
                messages=[{"role": "user", "content": user_message}],
            )
            return message.content[0].text
        except Exception as e:
            logger.error(f"Claude API 호출 실패: {e}")
            raise

    async def _acall_claude(
        self,
        system_prompt: str,
        user_message: str,
        max_tokens: int = 4096,
    ) -> str:
        """비동기 Claude API 호출 — 동기 호출을 워커 스레드로 오프로드.

        async execute() 안에서 _call_claude()를 직접 호출하면 이벤트 루프가
        API 응답 동안 통째로 블록된다 (v5.1 구조 결함). async 컨텍스트에서는
        이 메서드를 사용할 것.
        """
        return await asyncio.to_thread(
            self._call_claude, system_prompt, user_message, max_tokens
        )

    def _load_prompt(self, prompt_name: str) -> str:
        """
        프롬프트 템플릿 로드

        Args:
            prompt_name: 프롬프트 파일명 (확장자 제외)

        Returns:
            프롬프트 텍스트
        """
        prompt_path = self.prompts_dir / f"{prompt_name}.txt"

        if not prompt_path.exists():
            logger.warning(f"프롬프트 파일 없음: {prompt_path}")
            return ""

        return prompt_path.read_text(encoding="utf-8")

    def _extract_json(self, text: str) -> Dict[str, Any]:
        """
        텍스트에서 JSON 추출

        Args:
            text: JSON을 포함한 텍스트

        Returns:
            파싱된 JSON 딕셔너리
        """
        # JSON 블록 찾기 (```json ... ``` 또는 { ... })
        patterns = [
            r"```json\s*([\s\S]*?)\s*```",  # 코드 블록
            r"```\s*([\s\S]*?)\s*```",  # 일반 코드 블록
            r"(\{[\s\S]*\})",  # 중괄호 매칭
        ]

        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                json_str = match.group(1)
                try:
                    return json.loads(json_str)
                except json.JSONDecodeError:
                    continue

        # 폴백: max_tokens 도달 등으로 잘린 JSON 복구 시도 (v4.2)
        repaired = self._repair_truncated_json(text)
        if repaired:
            logger.warning("JSON이 잘려 있어 자동 복구로 파싱함 — max_tokens 확인 필요")
            return repaired

        logger.error(f"JSON 추출 실패 (응답 끝부분: ...{text[-200:]!r})")
        return {}

    @staticmethod
    def _repair_truncated_json(text: str) -> Optional[Dict[str, Any]]:
        """잘린 JSON을 괄호 균형 맞추기로 복구 시도.

        max_tokens 초과로 응답이 중간에 끊기면 기존 정규식 3종이 모두 실패해
        조용히 빈 dict가 되어 해당 Phase가 통째로 비는 문제의 완화책.
        마지막 완결 값까지 잘라내고 열린 괄호를 닫아 파싱한다.
        """
        start = text.find("{")
        if start < 0:
            return None
        s = text[start:]
        # 문자열 내부를 추적하며 괄호 스택 구성
        stack = []
        in_str = False
        esc = False
        last_safe = 0  # 마지막으로 값이 완결된 위치
        for i, ch in enumerate(s):
            if esc:
                esc = False
                continue
            if ch == "\\":
                esc = True
                continue
            if in_str:
                if ch == '"':
                    in_str = False
                continue
            if ch == '"':
                in_str = True
            elif ch in "{[":
                stack.append(ch)
            elif ch in "}]":
                if stack:
                    stack.pop()
                last_safe = i + 1
            elif ch == ",":
                last_safe = i
        if not stack and last_safe:
            candidate = s[:last_safe]
        else:
            # 잘린 꼬리 제거 후 열린 괄호 닫기
            candidate = s[:last_safe] if last_safe else s
            candidate = candidate.rstrip().rstrip(",")
            for opener in reversed(stack):
                candidate += "}" if opener == "{" else "]"
        try:
            result = json.loads(candidate)
            return result if isinstance(result, dict) else None
        except json.JSONDecodeError:
            return None

    def _truncate_text(self, text: str, max_chars: int = 30000) -> str:
        """텍스트 길이 제한"""
        if len(text) <= max_chars:
            return text
        return text[:max_chars] + "\n\n... (텍스트가 잘렸습니다)"
