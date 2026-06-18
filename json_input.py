import json
from pathlib import Path


def _remove_trailing_commas(text: str) -> str:
    """문자열 밖에서 ] 또는 } 바로 앞에 있는 쉼표만 제거합니다."""
    characters = list(text)
    in_string = False
    escaped = False

    for index, character in enumerate(characters):
        if in_string:
            if escaped:
                escaped = False
            elif character == "\\":
                escaped = True
            elif character == '"':
                in_string = False
            continue

        if character == '"':
            in_string = True
            continue

        if character != ",":
            continue

        next_index = index + 1
        while next_index < len(characters) and characters[next_index].isspace():
            next_index += 1
        if next_index < len(characters) and characters[next_index] in "]}":
            characters[index] = ""

    return "".join(characters)


def _diagnose_json_error(error: json.JSONDecodeError):
    message = error.msg.lower()

    if "property name enclosed in double quotes" in message:
        return (
            "객체의 키에 큰따옴표가 없거나 항목 사이의 쉼표 위치가 잘못되었을 수 있습니다.",
            '{"factor_name": "온도"}',
        )
    if "expecting ':' delimiter" in message:
        return (
            "키와 값 사이의 콜론(:)이 빠졌을 수 있습니다.",
            '{"factor_name": "온도"}',
        )
    if "expecting ',' delimiter" in message:
        return (
            "항목 사이의 쉼표(,)가 빠졌거나 문자열의 큰따옴표가 닫히지 않았을 수 있습니다.",
            '{"low": 10, "high": 20}',
        )
    if "unterminated string" in message:
        return (
            "문자열을 닫는 큰따옴표가 빠졌을 수 있습니다.",
            '{"objective": "수율 향상"}',
        )
    if "invalid control character" in message:
        return (
            "문자열 안에 줄바꿈이나 탭이 그대로 들어갔을 수 있습니다.",
            '{"note": "첫째 줄\\n둘째 줄"}',
        )
    if "extra data" in message:
        return (
            "하나의 JSON 값 뒤에 다른 내용이 추가되어 있을 수 있습니다.",
            '{"result": 10}',
        )
    if "expecting value" in message:
        return (
            "값이 빠졌거나 작은따옴표, True/False/None 등 JSON이 아닌 표기를 사용했을 수 있습니다.",
            '{"active": true, "note": null}',
        )
    return (
        "괄호, 쉼표, 콜론 또는 큰따옴표의 짝이 맞지 않을 수 있습니다.",
        '{"name": "예시", "values": [1, 2, 3]}',
    )


def load_json_input(path, label="JSON"):
    """JSON 텍스트를 직접 읽고 후행 쉼표를 허용하여 파싱합니다."""
    path = Path(path)
    text = path.read_text(encoding="utf-8-sig")
    cleaned_text = _remove_trailing_commas(text)

    try:
        return json.loads(cleaned_text)
    except json.JSONDecodeError as error:
        likely_cause, example_fix = _diagnose_json_error(error)
        raise ValueError(
            f"{label} 형식 오류: '{path}'\n"
            f"- 줄 번호: {error.lineno}줄 (열 {error.colno})\n"
            f"- 가능한 원인: {likely_cause}\n"
            f"- 수정 예시: {example_fix}"
        ) from error
