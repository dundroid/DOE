import json
import math
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment
from json_input import load_json_input


class DesignRecommender:
    """프로젝트 목표와 실행 제약을 바탕으로 DOE 설계를 추천합니다."""

    def __init__(self, project_goal_path: str):
        self.project_goal_path = Path(project_goal_path)
        self.project_goal = self._read_project_goal()

    def _read_project_goal(self):
        if not self.project_goal_path.is_file():
            raise FileNotFoundError(
                f"프로젝트 목표 JSON 파일을 찾을 수 없습니다: {self.project_goal_path}"
            )

        data = load_json_input(self.project_goal_path, "프로젝트 목표 JSON")

        if not isinstance(data, dict):
            raise ValueError("프로젝트 목표 JSON의 최상위 구조는 객체여야 합니다.")

        factors = data.get("factors")
        if not isinstance(factors, list) or not factors:
            raise ValueError(
                "프로젝트 목표 JSON에는 비어 있지 않은 'factors' 목록이 필요합니다."
            )
        if not data.get("objective"):
            raise ValueError("프로젝트 목표 JSON에는 'objective'가 필요합니다.")
        if not data.get("stage"):
            raise ValueError("프로젝트 목표 JSON에는 'stage'가 필요합니다.")

        try:
            max_runs = int(data.get("max_runs"))
        except (TypeError, ValueError) as exc:
            raise ValueError(
                "프로젝트 목표 JSON에는 양의 정수 'max_runs'가 필요합니다."
            ) from exc
        if max_runs <= 0:
            raise ValueError("'max_runs'는 0보다 커야 합니다.")

        data["max_runs"] = max_runs
        data["factors"] = [str(factor) for factor in factors]
        return data

    def recommend(self):
        objective = str(self.project_goal["objective"])
        stage = str(self.project_goal["stage"]).strip().lower()
        max_runs = self.project_goal["max_runs"]
        factor_count = len(self.project_goal["factors"])

        candidates = self._build_candidates(factor_count)
        for candidate in candidates:
            candidate["within_run_limit"] = (
                candidate["expected_runs"] is not None
                and candidate["expected_runs"] <= max_runs
            )
            candidate["_score"] = self._score_candidate(
                candidate,
                stage,
                objective,
                max_runs,
                factor_count,
            )

        feasible = [
            candidate
            for candidate in candidates
            if candidate["within_run_limit"] and candidate["_score"] > -100
        ]
        ranked_pool = feasible if feasible else candidates
        recommended = max(ranked_pool, key=lambda item: item["_score"])

        rationale = self._build_rationale(
            recommended,
            stage,
            objective,
            max_runs,
            factor_count,
            bool(feasible),
        )

        comparison = []
        for candidate in sorted(
            candidates,
            key=lambda item: item["_score"],
            reverse=True,
        ):
            comparison.append(
                {
                    "design": candidate["design"],
                    "expected_runs": candidate["expected_runs"],
                    "within_run_limit": candidate["within_run_limit"],
                    "limitations": candidate["limitations"],
                }
            )

        return {
            "recommended_design": recommended["design"],
            "expected_runs": recommended["expected_runs"],
            "rationale": rationale,
            "limitations": recommended["limitations"],
            "input_summary": {
                "objective": objective,
                "stage": self.project_goal["stage"],
                "max_runs": max_runs,
                "factor_count": factor_count,
                "factors": self.project_goal["factors"],
            },
            "candidate_comparison": comparison,
        }

    def save(self):
        recommendation = self.recommend()
        output_dir = Path("results")
        output_dir.mkdir(parents=True, exist_ok=True)
        excel_path = output_dir / "design_recommendation.xlsx"
        json_path = output_dir / "design_recommendation.json"

        with json_path.open("w", encoding="utf-8") as file:
            json.dump(recommendation, file, indent=2, ensure_ascii=False)

        recommendation_df = pd.DataFrame(
            [
                {
                    "추천 DOE 설계": recommendation["recommended_design"],
                    "예상 실험 수": recommendation["expected_runs"],
                    "추천 근거": recommendation["rationale"],
                    "제한사항": recommendation["limitations"],
                }
            ]
        )
        comparison_df = pd.DataFrame(
            recommendation["candidate_comparison"]
        ).rename(
            columns={
                "design": "DOE 설계",
                "expected_runs": "예상 실험 수",
                "within_run_limit": "실험 수 제한 충족",
                "limitations": "제한사항",
            }
        )
        input_summary = recommendation["input_summary"]
        input_df = pd.DataFrame(
            [
                {"항목": "실험 목적", "값": input_summary["objective"]},
                {"항목": "실험 단계", "값": input_summary["stage"]},
                {"항목": "최대 실험 수", "값": input_summary["max_runs"]},
                {"항목": "인자 개수", "값": input_summary["factor_count"]},
                {
                    "항목": "인자",
                    "값": ", ".join(input_summary["factors"]),
                },
                {
                    "항목": "입력 파일 원칙",
                    "값": (
                        "사용자가 편집하는 입력 파일은 JSON을 사용하세요. "
                        "이 Excel 파일은 자동 생성된 검토·보고용 출력입니다."
                    ),
                },
            ]
        )

        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            recommendation_df.to_excel(
                writer,
                sheet_name="Recommendation",
                index=False,
            )
            comparison_df.to_excel(
                writer,
                sheet_name="Design_Comparison",
                index=False,
            )
            input_df.to_excel(writer, sheet_name="Project_Input", index=False)

            for worksheet in writer.sheets.values():
                worksheet.freeze_panes = "A2"

            recommendation_sheet = writer.sheets["Recommendation"]
            for column in ["C", "D"]:
                recommendation_sheet.column_dimensions[column].width = 70
                for cell in recommendation_sheet[column]:
                    cell.alignment = Alignment(
                        wrap_text=True,
                        vertical="top",
                    )

            comparison_sheet = writer.sheets["Design_Comparison"]
            comparison_sheet.column_dimensions["D"].width = 70
            for column in ["D"]:
                for cell in comparison_sheet[column]:
                    cell.alignment = Alignment(
                        wrap_text=True,
                        vertical="top",
                    )

            input_sheet = writer.sheets["Project_Input"]
            input_sheet.column_dimensions["A"].width = 24
            input_sheet.column_dimensions["B"].width = 90
            for cell in input_sheet["B"]:
                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top",
                )

        print(f"[DesignRecommender] 추천 DOE 설계 Excel 보고서 저장 완료: {excel_path}")
        print(f"[DesignRecommender] JSON 결과 저장 완료: {json_path}")
        return str(excel_path), str(json_path)

    def _build_candidates(self, factor_count):
        full_runs = 2 ** factor_count
        fractional_runs = self._fractional_factorial_runs(factor_count)
        pb_runs = max(4, 4 * math.ceil((factor_count + 1) / 4))
        bbd_runs = (
            2 * factor_count * (factor_count - 1) + 3
            if factor_count >= 3
            else None
        )
        ccd_runs = 2 ** factor_count + 2 * factor_count + 5
        dsd_runs = (
            2 * factor_count + 1
            if factor_count % 2 == 0
            else 2 * factor_count + 3
        )

        return [
            {
                "design": "Full Factorial",
                "expected_runs": full_runs,
                "advantages": (
                    "2수준 설계에서 분할 없이 모든 주효과와 상호작용을 추정합니다."
                ),
                "limitations": (
                    "실험 수가 지수적으로 증가하며 2수준 설계만으로는 "
                    "이차 곡률을 추정할 수 없습니다."
                ),
            },
            {
                "design": "Fractional Factorial",
                "expected_runs": fractional_runs,
                "advantages": (
                    "완전요인설계보다 적은 실험으로 주효과와 일부 상호작용을 선별합니다."
                ),
                "limitations": (
                    "일부 효과가 교락되므로 실행 전에 generator와 resolution을 "
                    "확정해야 합니다."
                ),
            },
            {
                "design": "Plackett-Burman",
                "expected_runs": pb_runs,
                "advantages": (
                    "초기 스크리닝에서 적은 실험으로 중요한 주효과를 찾는 데 효율적입니다."
                ),
                "limitations": (
                    "상호작용이 주효과와 교락될 수 있으며 곡률을 추정하지 못합니다."
                ),
            },
            {
                "design": "Box-Behnken",
                "expected_runs": bbd_runs,
                "advantages": (
                    "모든 인자를 동시에 극단값으로 설정하지 않고 이차 반응표면을 추정합니다."
                ),
                "limitations": (
                    "최소 3개의 정량 인자가 필요하며 순수 초기 스크리닝에는 덜 적합합니다."
                ),
            },
            {
                "design": "CCD",
                "expected_runs": ccd_runs,
                "advantages": (
                    "이차 모델링, 곡률 추정 및 결과 최적화를 지원합니다."
                ),
                "limitations": (
                    "실험 수가 비교적 많고 축점이 기존 인자 범위를 벗어날 수 있습니다."
                ),
            },
            {
                "design": "Definitive Screening Design",
                "expected_runs": dsd_runs,
                "advantages": (
                    "주효과를 효율적으로 선별하면서 정량 인자의 곡률도 탐지할 수 있습니다."
                ),
                "limitations": (
                    "상호작용 추정이 제한적이며 인자 유형과 사용 가능한 생성기에 따라 "
                    "실제 실험 수가 달라질 수 있습니다."
                ),
            },
        ]

    @staticmethod
    def _fractional_factorial_runs(factor_count):
        minimum = max(4, factor_count + 1)
        return 2 ** math.ceil(math.log2(minimum))

    @staticmethod
    def _score_candidate(
        candidate,
        stage,
        objective,
        max_runs,
        factor_count,
    ):
        design = candidate["design"]
        runs = candidate["expected_runs"]
        if runs is None:
            return -1000

        score = 0.0
        if runs <= max_runs:
            score += 5.0
            score += 2.0 * (max_runs - runs) / max_runs
        else:
            score -= 10.0 + (runs - max_runs) / max_runs

        objective_text = objective.lower()
        screening_stage = any(
            keyword in stage
            for keyword in [
                "screen",
                "explor",
                "early",
                "discovery",
                "스크리닝",
                "탐색",
                "초기",
            ]
        )
        optimization_stage = any(
            keyword in stage
            for keyword in [
                "optim",
                "response surface",
                "refine",
                "최적화",
                "반응표면",
                "정교화",
            ]
        )
        curvature_requested = any(
            keyword in objective_text
            for keyword in [
                "curvature",
                "quadratic",
                "optimum",
                "optimize",
                "곡률",
                "이차",
                "최적",
            ]
        )
        interaction_requested = any(
            keyword in objective_text
            for keyword in [
                "interaction",
                "synergy",
                "combined",
                "상호작용",
                "시너지",
                "복합",
            ]
        )

        if screening_stage:
            preferences = {
                "Definitive Screening Design": 6.0,
                "Fractional Factorial": 5.0,
                "Plackett-Burman": 4.5,
                "Full Factorial": 3.0 if factor_count <= 4 else 0.0,
                "Box-Behnken": -2.0,
                "CCD": -2.0,
            }
            score += preferences.get(design, 0.0)

        if optimization_stage or curvature_requested:
            preferences = {
                "CCD": 6.0,
                "Box-Behnken": 5.5,
                "Definitive Screening Design": 2.5,
                "Full Factorial": 1.0,
                "Fractional Factorial": -1.0,
                "Plackett-Burman": -3.0,
            }
            score += preferences.get(design, 0.0)

        if interaction_requested:
            if design == "Full Factorial":
                score += 4.0
            elif design == "Fractional Factorial":
                score += 2.0
            elif design == "Plackett-Burman":
                score -= 3.0

        if design == "Plackett-Burman" and max_runs < 2 * factor_count + 1:
            score += 2.0
        if design == "Full Factorial" and runs == max_runs:
            score += 1.0

        return score

    @staticmethod
    def _build_rationale(
        recommended,
        stage,
        objective,
        max_runs,
        factor_count,
        has_feasible_design,
    ):
        run_text = (
            f"예상 실험 수 {recommended['expected_runs']}회가 "
            f"최대 {max_runs}회 제한 이내입니다"
            if recommended["expected_runs"] <= max_runs
            else (
                f"예상 실험 수 {recommended['expected_runs']}회가 "
                f"최대 {max_runs}회 제한을 초과합니다"
            )
        )
        feasibility_note = (
            ""
            if has_feasible_design
            else " 현재 실험 수 제한을 완전히 만족하는 후보 설계가 없습니다."
        )
        return (
            f"인자 {factor_count}개, 실험 단계 '{stage}' 조건에서 "
            f"{run_text}. 실험 목적 '{objective}'도 함께 고려하여 "
            f"{recommended['design']}을(를) 추천합니다.{feasibility_note} "
            "예상 실험 수는 계획 단계 추정값입니다. 실행 전에 중심점, 반복, "
            "블록 및 설계 generator를 확정하세요."
        )
