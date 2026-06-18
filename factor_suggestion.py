import json
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment
from json_input import load_json_input


class FactorSuggester:
    """이전 실험 관찰 기록에서 DOE 팩터와 응답 후보를 제안합니다."""

    OUTPUT_COLUMNS = [
        "rank",
        "candidate_name",
        "suggested_role",
        "priority",
        "reason",
        "suggested_low",
        "suggested_high",
        "notes",
    ]

    def __init__(self, history_path: str):
        self.history_path = Path(history_path)
        self.history = self._read_history()

    def _read_history(self):
        if not self.history_path.is_file():
            raise FileNotFoundError(
                f"실험 이력 JSON 파일을 찾을 수 없습니다: {self.history_path}"
            )

        history = load_json_input(self.history_path, "실험 이력 JSON")

        if not isinstance(history, dict):
            raise ValueError("실험 이력 JSON의 최상위 구조는 객체여야 합니다.")

        observations = history.get("observations")
        if not isinstance(observations, list) or not observations:
            raise ValueError(
                "실험 이력 JSON에는 비어 있지 않은 'observations' 목록이 필요합니다."
            )

        return history

    def suggest(self):
        observations = self.history["observations"]
        objective = str(self.history.get("objective", ""))
        project = str(self.history.get("project", ""))

        condition_values = defaultdict(list)
        condition_frequency = defaultdict(int)
        result_values = defaultdict(list)
        result_frequency = defaultdict(int)
        comments = []

        for observation in observations:
            if not isinstance(observation, dict):
                continue

            condition = observation.get("condition", {})
            result = observation.get("result", {})
            comment = str(observation.get("comment", ""))
            comments.append(comment)

            if isinstance(condition, dict):
                for key, value in condition.items():
                    condition_frequency[str(key)] += 1
                    condition_values[str(key)].append(value)

            if isinstance(result, dict):
                for key, value in result.items():
                    result_frequency[str(key)] += 1
                    result_values[str(key)].append(value)

        comment_text = " ".join(comments)
        total_observations = len(observations)
        suggestions = []

        for candidate, values in condition_values.items():
            unique_values = self._unique_values(values)
            varied = len(unique_values) > 1
            frequency = condition_frequency[candidate]
            comment_mentions = self._mention_count(candidate, comment_text)
            objective_mentioned = self._is_mentioned(candidate, objective)

            score = 0.0
            score += 4.0 if varied else 0.0
            score += 2.0 * frequency / total_observations
            score += min(comment_mentions, 2) * 1.0
            score += 2.0 if objective_mentioned else 0.0

            role = "factor" if varied else "hold_constant"
            priority = self._priority(score, role)
            low, high, range_note = self._suggest_range(values)

            reason_parts = [
                f"전체 {total_observations}개 관찰 중 {frequency}회 등장",
                (
                    f"관찰값 {len(unique_values)}개로 변화함"
                    if varied
                    else "이력에서 동일한 값으로 유지됨"
                ),
            ]
            if comment_mentions:
                reason_parts.append(
                    f"의견에서 {comment_mentions}회 언급됨"
                )
            if objective_mentioned:
                reason_parts.append("실험 목적과 관련됨")

            suggestions.append(
                {
                    "candidate_name": candidate,
                    "suggested_role": role,
                    "priority": priority,
                    "reason": "; ".join(reason_parts) + ".",
                    "suggested_low": low,
                    "suggested_high": high,
                    "notes": range_note,
                    "_score": score,
                }
            )

        for candidate, values in result_values.items():
            frequency = result_frequency[candidate]
            comment_mentions = self._mention_count(candidate, comment_text)
            objective_mentioned = self._is_mentioned(candidate, objective)
            numeric_values = self._numeric_values(values)

            score = 3.0
            score += 2.0 * frequency / total_observations
            score += min(comment_mentions, 2) * 1.0
            score += 2.0 if objective_mentioned else 0.0

            reason_parts = [
                f"전체 {total_observations}개 관찰 중 {frequency}회 결과로 기록됨"
            ]
            if objective_mentioned:
                reason_parts.append("실험 목적과 직접 관련됨")
            if comment_mentions:
                reason_parts.append(
                    f"의견에서 {comment_mentions}회 언급됨"
                )

            notes = "DOE 결과(Response) 후보입니다."
            if numeric_values:
                notes += (
                    f" 관찰 범위: {min(numeric_values)} ~ "
                    f"{max(numeric_values)}."
                )

            suggestions.append(
                {
                    "candidate_name": candidate,
                    "suggested_role": "response",
                    "priority": self._priority(score, "response"),
                    "reason": "; ".join(reason_parts) + ".",
                    "suggested_low": None,
                    "suggested_high": None,
                    "notes": notes,
                    "_score": score,
                }
            )

        if not suggestions:
            raise ValueError(
                "관찰 기록에서 condition 또는 result 키를 찾을 수 없습니다."
            )

        role_order = {"factor": 0, "response": 1, "hold_constant": 2}
        suggestions.sort(
            key=lambda item: (
                role_order.get(item["suggested_role"], 9),
                -item["_score"],
                item["candidate_name"].lower(),
            )
        )
        role_ranks = defaultdict(int)
        for suggestion in suggestions:
            role = suggestion["suggested_role"]
            rank_group = "response" if role == "response" else "candidate"
            role_ranks[rank_group] += 1
            suggestion["rank"] = role_ranks[rank_group]
            suggestion.pop("_score", None)

        return {
            "project": project,
            "objective": objective,
            "source_history": str(self.history_path),
            "suggestions": suggestions,
        }

    def save(self):
        output = self.suggest()
        output_dir = Path("results")
        output_dir.mkdir(parents=True, exist_ok=True)
        json_path = output_dir / "factor_suggestions.json"
        excel_path = output_dir / "factor_suggestions.xlsx"

        with json_path.open("w", encoding="utf-8") as file:
            json.dump(output, file, indent=2, ensure_ascii=False)

        suggestions = pd.DataFrame(
            output["suggestions"],
            columns=self.OUTPUT_COLUMNS,
        )
        factor_candidates = suggestions[
            suggestions["suggested_role"].isin(["factor", "hold_constant"])
        ].copy().rename(columns=self._excel_column_names())
        suggested_responses = suggestions[
            suggestions["suggested_role"] == "response"
        ].copy().rename(columns=self._excel_column_names())
        notes = pd.DataFrame(
            [
                {"item": "프로젝트", "note": output["project"]},
                {"item": "실험 목적", "note": output["objective"]},
                {"item": "이력 원본", "note": output["source_history"]},
                {
                    "item": "입력 파일 원칙",
                    "note": (
                        "사용자가 편집하는 입력 파일은 JSON을 사용하세요. "
                        "이 Excel 파일은 자동 생성된 검토·보고용 출력입니다."
                    ),
                },
                {
                    "item": "추천 한계",
                    "note": (
                        "우선순위는 값 변화, 빈도, 의견 및 실험 목적을 기반으로 한 "
                        "휴리스틱 추천입니다. DOE 실행 전에 실행 가능성, 안전성 및 "
                        "범위를 확인하세요."
                    ),
                },
            ]
        )
        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            factor_candidates.to_excel(
                writer,
                sheet_name="Factor_Candidates",
                index=False,
            )
            suggested_responses.to_excel(
                writer,
                sheet_name="Suggested_Responses",
                index=False,
            )
            notes.to_excel(writer, sheet_name="Notes", index=False)

            for worksheet in writer.sheets.values():
                worksheet.freeze_panes = "A2"

            notes_sheet = writer.sheets["Notes"]
            notes_sheet.column_dimensions["A"].width = 28
            notes_sheet.column_dimensions["B"].width = 110
            for cell in notes_sheet["B"]:
                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top",
                )

        print(f"[FactorSuggester] JSON 결과 저장 완료: {json_path}")
        print(f"[FactorSuggester] 추천 인자 Excel 보고서 저장 완료: {excel_path}")
        return str(excel_path), str(json_path)

    @staticmethod
    def _excel_column_names():
        return {
            "rank": "순위",
            "candidate_name": "후보 이름",
            "suggested_role": "추천 역할",
            "priority": "우선순위",
            "reason": "추천 근거",
            "suggested_low": "추천 최소값",
            "suggested_high": "추천 최대값",
            "notes": "비고",
        }

    @staticmethod
    def _canonical_value(value):
        try:
            return json.dumps(value, sort_keys=True, ensure_ascii=False)
        except TypeError:
            return str(value)

    def _unique_values(self, values):
        return {
            self._canonical_value(value)
            for value in values
            if value is not None
        }

    @staticmethod
    def _numeric_values(values):
        numeric_values = []
        for value in values:
            if isinstance(value, bool) or value is None:
                continue
            try:
                numeric_values.append(float(value))
            except (TypeError, ValueError):
                continue
        return numeric_values

    def _suggest_range(self, values):
        numeric_values = self._numeric_values(values)
        if numeric_values:
            low = min(numeric_values)
            high = max(numeric_values)
            return low, high, "관찰된 숫자값의 최소·최대 범위를 제안합니다."

        observed = [
            value
            for value in values
            if value is not None
        ]
        unique_display = list(
            dict.fromkeys(self._canonical_value(value) for value in observed)
        )
        note = "관찰된 범주형 값: " + ", ".join(unique_display)
        return None, None, note

    @staticmethod
    def _tokens(text):
        return set(re.findall(r"[A-Za-z0-9가-힣]+", str(text).lower()))

    def _is_mentioned(self, candidate, text):
        candidate_tokens = {
            token for token in self._tokens(candidate) if len(token) >= 3
        }
        text_tokens = self._tokens(text)
        return bool(candidate_tokens & text_tokens)

    def _mention_count(self, candidate, text):
        candidate_tokens = {
            token for token in self._tokens(candidate) if len(token) >= 3
        }
        text_tokens = re.findall(r"[A-Za-z0-9가-힣]+", str(text).lower())
        if not candidate_tokens:
            return 0
        return sum(text_tokens.count(token) for token in candidate_tokens)

    @staticmethod
    def _priority(score, role):
        if role == "hold_constant":
            return "medium" if score >= 4.0 else "low"
        if score >= 6.0:
            return "high"
        if score >= 3.5:
            return "medium"
        return "low"
