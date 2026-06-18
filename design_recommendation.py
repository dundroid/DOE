import json
import math
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment


class DesignRecommender:
    """프로젝트 목표와 실행 제약을 바탕으로 DOE 설계를 추천합니다."""

    def __init__(self, project_goal_path: str):
        self.project_goal_path = Path(project_goal_path)
        self.project_goal = self._read_project_goal()

    def _read_project_goal(self):
        if not self.project_goal_path.is_file():
            raise FileNotFoundError(
                f"Project goal JSON file not found: {self.project_goal_path}"
            )

        try:
            with self.project_goal_path.open("r", encoding="utf-8-sig") as file:
                data = json.load(file)
        except json.JSONDecodeError as exc:
            raise ValueError(
                f"Invalid JSON in project goal file "
                f"'{self.project_goal_path}': {exc}"
            ) from exc

        if not isinstance(data, dict):
            raise ValueError("Project goal JSON must contain one top-level object.")

        factors = data.get("factors")
        if not isinstance(factors, list) or not factors:
            raise ValueError(
                "Project goal JSON must contain a non-empty 'factors' list."
            )
        if not data.get("objective"):
            raise ValueError("Project goal JSON must include 'objective'.")
        if not data.get("stage"):
            raise ValueError("Project goal JSON must include 'stage'.")

        try:
            max_runs = int(data.get("max_runs"))
        except (TypeError, ValueError) as exc:
            raise ValueError(
                "Project goal JSON must include a positive integer 'max_runs'."
            ) from exc
        if max_runs <= 0:
            raise ValueError("'max_runs' must be greater than zero.")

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
                    "recommended_design": recommendation["recommended_design"],
                    "expected_runs": recommendation["expected_runs"],
                    "rationale": recommendation["rationale"],
                    "limitations": recommendation["limitations"],
                }
            ]
        )
        comparison_df = pd.DataFrame(recommendation["candidate_comparison"])
        input_summary = recommendation["input_summary"]
        input_df = pd.DataFrame(
            [
                {"field": "objective", "value": input_summary["objective"]},
                {"field": "stage", "value": input_summary["stage"]},
                {"field": "max_runs", "value": input_summary["max_runs"]},
                {"field": "factor_count", "value": input_summary["factor_count"]},
                {
                    "field": "factors",
                    "value": ", ".join(input_summary["factors"]),
                },
                {
                    "field": "input policy",
                    "value": (
                        "Edit the JSON input file. This Excel workbook is a "
                        "generated review/report output."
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

        print(f"[DesignRecommender] Excel report saved: {excel_path}")
        print(f"[DesignRecommender] JSON output saved: {json_path}")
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
                    "Estimates all main effects and interactions without "
                    "fractionation for a two-level design."
                ),
                "limitations": (
                    "Run count grows exponentially and two-level designs do "
                    "not estimate quadratic curvature by themselves."
                ),
            },
            {
                "design": "Fractional Factorial",
                "expected_runs": fractional_runs,
                "advantages": (
                    "Screens main effects and selected interactions with fewer "
                    "runs than a full factorial."
                ),
                "limitations": (
                    "Some effects are aliased; the exact generator and "
                    "resolution must be selected before execution."
                ),
            },
            {
                "design": "Plackett-Burman",
                "expected_runs": pb_runs,
                "advantages": (
                    "Very run-efficient for identifying important main "
                    "effects during early screening."
                ),
                "limitations": (
                    "Interactions are generally confounded with main effects "
                    "and curvature is not estimated."
                ),
            },
            {
                "design": "Box-Behnken",
                "expected_runs": bbd_runs,
                "advantages": (
                    "Estimates quadratic response surfaces without requiring "
                    "all factors at simultaneous extreme settings."
                ),
                "limitations": (
                    "Requires at least three quantitative factors and is less "
                    "appropriate for pure early-stage screening."
                ),
            },
            {
                "design": "CCD",
                "expected_runs": ccd_runs,
                "advantages": (
                    "Supports quadratic modeling, curvature estimation, and "
                    "response optimization."
                ),
                "limitations": (
                    "Usually needs more runs and axial points may extend beyond "
                    "the original factor ranges."
                ),
            },
            {
                "design": "Definitive Screening Design",
                "expected_runs": dsd_runs,
                "advantages": (
                    "Screens main effects efficiently while allowing detection "
                    "of curvature for quantitative factors."
                ),
                "limitations": (
                    "Interaction estimation is selective and practical run "
                    "counts can vary with factor types and available generators."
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
            for keyword in ["screen", "explor", "early", "discovery"]
        )
        optimization_stage = any(
            keyword in stage
            for keyword in ["optim", "response surface", "refine"]
        )
        curvature_requested = any(
            keyword in objective_text
            for keyword in ["curvature", "quadratic", "optimum", "optimize"]
        )
        interaction_requested = any(
            keyword in objective_text
            for keyword in ["interaction", "synergy", "combined"]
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
            f"estimated {recommended['expected_runs']} runs fit within the "
            f"{max_runs}-run limit"
            if recommended["expected_runs"] <= max_runs
            else (
                f"the estimated {recommended['expected_runs']} runs exceed "
                f"the {max_runs}-run limit"
            )
        )
        feasibility_note = (
            ""
            if has_feasible_design
            else " No listed design fully satisfies the current run limit."
        )
        return (
            f"{recommended['design']} is recommended for the '{stage}' stage "
            f"with {factor_count} factors because {run_text}. The recommendation "
            f"also considers the objective: '{objective}'.{feasibility_note} "
            "Expected runs are planning estimates; finalize center points, "
            "replicates, blocks, and design generators before execution."
        )
