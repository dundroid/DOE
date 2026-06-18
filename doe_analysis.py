import pandas as pd
from pathlib import Path
import json
import re
from itertools import combinations

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
import statsmodels.api as sm
import statsmodels.formula.api as smf

from json_input import load_json_input

"""DOE 분석 모듈
결과 데이터를 읽고 주효과, 상호작용, 회귀 모델, ANOVA 를 수행합니다.
"""


class DOEAnalyzer:
    def __init__(self, run_table_path: str, results_path: str):
        self.run_table_path = run_table_path
        self.results_path = results_path
        self.run_table = self._read_excel_sheet(run_table_path, "Run_Table")
        self.results = self._read_results(results_path)
        self.response_config = self._read_response_config(run_table_path)

    def _read_response_config(self, run_table_path):
        """생성 워크북의 response goal 설정을 읽습니다."""
        path = Path(run_table_path)
        try:
            with pd.ExcelFile(path, engine="openpyxl") as workbook:
                if "Response_Config" not in workbook.sheet_names:
                    return pd.DataFrame(
                        columns=[
                            "response_name",
                            "goal",
                            "target_value",
                        ]
                    )
            config = pd.read_excel(
                path,
                sheet_name="Response_Config",
                engine="openpyxl",
            )
        except Exception as exc:
            raise ValueError(
                f"Response_Config를 읽지 못했습니다: {exc}"
            ) from exc

        if "response_name" not in config.columns:
            raise ValueError(
                "Response_Config 시트에 'response_name' 컬럼이 없습니다."
            )
        if "goal" not in config.columns:
            config["goal"] = "maximize"
        if "target_value" not in config.columns:
            config["target_value"] = None
        config["response_name"] = (
            config["response_name"].fillna("").astype(str).str.strip()
        )
        config["goal"] = (
            config["goal"].fillna("maximize").astype(str).str.lower()
        )
        return config

    def _read_excel_sheet(self, file_path: str, sheet_name: str):
        """Excel 워크북을 openpyxl 엔진으로 확인한 뒤 지정 시트를 읽습니다."""
        path = Path(file_path)
        print(f"[DOEAnalyzer] Excel 파일 읽는 중: {path}")

        if not path.is_file():
            message = f"Excel 파일을 찾을 수 없습니다: {path}"
            print(f"[DOEAnalyzer] 워크북 로드 실패: {message}")
            raise FileNotFoundError(message)

        try:
            with pd.ExcelFile(path, engine="openpyxl") as workbook:
                sheet_names = workbook.sheet_names
                print(f"[DOEAnalyzer] 확인된 시트: {sheet_names}")

                if sheet_name not in sheet_names:
                    raise ValueError(
                        f"필수 시트 '{sheet_name}'을(를) {path}에서 찾을 수 없습니다. "
                        f"사용 가능한 시트: {sheet_names}"
                    )

                data = pd.read_excel(
                    path,
                    sheet_name=sheet_name,
                    engine="openpyxl",
                )

            print(
                f"[DOEAnalyzer] 워크북 로드 완료: "
                f"{path} (sheet: {sheet_name})"
            )
            return data
        except Exception as exc:
            print(f"[DOEAnalyzer] 워크북 로드 실패: {path}")
            print(f"[DOEAnalyzer] 오류: {exc}")
            raise ValueError(
                f"openpyxl로 Excel 워크북을 읽지 못했습니다 '{path}': {exc}"
            ) from exc

    def _read_results(self, results_path: str):
        """결과 파일을 읽음 (.xlsx, .csv, .txt, .json 지원)
        
        CSV 파일의 경우 다음 인코딩을 순서대로 시도합니다:
        1. utf-8-sig (BOM이 있는 UTF-8)
        2. utf-8
        3. cp949 (한국어 Windows 기본 인코딩)
        4. euc-kr (한국어 Unix 인코딩)
        
        JSON 파일은 UTF-8로 저장되어야 합니다.
        """
        path = Path(results_path)
        suffix = path.suffix.lower()

        if suffix == ".csv":
            print(f"[DOEAnalyzer] CSV 결과 파일 읽는 중: {path}")
            if not path.is_file():
                raise FileNotFoundError(f"결과 파일을 찾을 수 없습니다: {path}")
            
            # 시도할 인코딩 목록
            encodings = ["utf-8-sig", "utf-8", "cp949", "euc-kr"]
            results = None
            successful_encoding = None
            
            for encoding in encodings:
                try:
                    results = pd.read_csv(path, encoding=encoding)
                    successful_encoding = encoding
                    print(f"[DOEAnalyzer] CSV 인코딩: {encoding}")
                    print(f"[DOEAnalyzer] 결과 파일 로드 완료: {path}")
                    return results
                except (UnicodeDecodeError, LookupError) as e:
                    print(f"[DOEAnalyzer] 인코딩 '{encoding}' 읽기 실패: {str(e)[:50]}")
                    continue
            
            # 모든 인코딩이 실패한 경우
            raise ValueError(
                f"지원 인코딩으로 CSV 결과 파일을 읽지 못했습니다 '{path}'. "
                f"시도한 인코딩: {encodings}"
            )
        elif suffix == ".xlsx":
            return self._read_excel_sheet(path, "Results")
        elif suffix == ".txt":
            print(f"[DOEAnalyzer] TXT 결과 파일 읽는 중: {path}")
            if not path.is_file():
                raise FileNotFoundError(f"결과 파일을 찾을 수 없습니다: {path}")

            encodings = ["utf-8-sig", "utf-8", "cp949", "euc-kr"]
            for encoding in encodings:
                try:
                    text = path.read_text(encoding=encoding)
                    first_line = next(
                        (line for line in text.splitlines() if line.strip()),
                        "",
                    )
                    if not first_line:
                        raise ValueError(f"TXT 결과 파일이 비어 있습니다: {path}")

                    if "\t" in first_line:
                        separator = "\t"
                        delimiter_name = "탭"
                    elif "," in first_line:
                        separator = ","
                        delimiter_name = "쉼표"
                    else:
                        separator = r"\s+"
                        delimiter_name = "공백"
                    results = pd.read_csv(
                        path,
                        sep=separator,
                        encoding=encoding,
                        skipinitialspace=True,
                        engine="python",
                    )
                    results.columns = [
                        str(column).strip() for column in results.columns
                    ]
                    print(
                        f"[DOEAnalyzer] TXT 구분자: {delimiter_name}, "
                        f"인코딩: {encoding}"
                    )
                    print(f"[DOEAnalyzer] 결과 파일 로드 완료: {path}")
                    return results
                except (UnicodeDecodeError, LookupError):
                    continue

            raise ValueError(
                f"지원 인코딩으로 TXT 결과 파일을 읽지 못했습니다 '{path}'. "
                f"시도한 인코딩: {encodings}"
            )
        elif suffix == ".json":
            print(f"[DOEAnalyzer] JSON 결과 파일 읽는 중: {path}")
            if not path.is_file():
                raise FileNotFoundError(f"결과 파일을 찾을 수 없습니다: {path}")
            try:
                data = load_json_input(path, "결과 JSON")
                # JSON을 DataFrame으로 변환 (리스트 또는 딕셔너리 형식 지원)
                if isinstance(data, list):
                    results = pd.DataFrame(data)
                elif isinstance(data, dict):
                    results = pd.DataFrame([data])
                else:
                    raise ValueError(f"JSON 형식 오류: list 또는 dict가 필요하지만 {type(data)}이(가) 입력되었습니다.")
                print(f"[DOEAnalyzer] 결과 파일 로드 완료: {path}")
                return results
            except Exception as e:
                print(f"[DOEAnalyzer] 결과 파일 로드 실패: {path}")
                print(f"[DOEAnalyzer] 오류: {e}")
                raise ValueError(f"JSON 결과 파일을 읽지 못했습니다 '{path}': {e}") from e
        else:
            raise ValueError(
                f"지원하지 않는 결과 파일 형식입니다: {path}. "
                ".csv, .txt, .xlsx 또는 .json을 사용하세요."
            )


    def _prepare_data(self):
        """결과와 run table을 Run 컬럼으로 병합하여 회귀 분석용 데이터 준비"""
        results = self.results.copy()
        run_table = self.run_table.copy()

        if "Run" not in results.columns:
            raise ValueError(
                "결과 파일에 필수 컬럼 'Run'이 없습니다.\n"
                "예시: Run Purity Recovery"
            )
        if "Run" not in run_table.columns:
            raise ValueError(
                f"'{self.run_table_path}'의 Run_Table 시트에 'Run' 컬럼이 없습니다."
            )

        input_value_cols = [col for col in results.columns if col != "Run"]
        configured_responses = []
        if not self.response_config.empty:
            configured_responses = [
                str(name).strip()
                for name in self.response_config["response_name"].dropna()
                if str(name).strip()
            ]

        if configured_responses:
            response_cols = [
                response
                for response in configured_responses
                if response in results.columns
            ]
            missing_responses = [
                response
                for response in configured_responses
                if response not in results.columns
            ]
            extra_cols = [
                column
                for column in input_value_cols
                if column not in configured_responses
            ]
            if missing_responses:
                print(
                    "[DOEAnalyzer] 경고: 결과 파일에 없는 설정 response는 "
                    f"건너뜁니다: {missing_responses}"
                )
            if extra_cols:
                print(
                    "[DOEAnalyzer] 경고: Response_Config에 없는 추가 컬럼은 "
                    f"무시합니다: {extra_cols}"
                )
            if not response_cols:
                raise ValueError(
                    "분석할 response 컬럼이 없습니다.\n"
                    "결과 파일의 컬럼 이름이 Response_Config의 response_name과 "
                    f"일치하는지 확인하세요: {configured_responses}"
                )
        else:
            response_cols = input_value_cols
            if not response_cols:
                raise ValueError(
                    f"결과 파일에서 response 컬럼을 찾을 수 없습니다: "
                    f"{self.results_path}"
                )

        metadata_cols = [
            col
            for col in ["Standard_Order", "Randomized_Order"]
            if col in run_table.columns
        ]

        # 실행 순서 메타데이터와 response 컬럼은 factor 계산에서 제외합니다.
        factor_cols = [
            col
            for col in run_table.columns
            if col != "Run"
            and col not in metadata_cols
            and col not in response_cols
        ]
        if not factor_cols:
            raise ValueError(
                f"Run_Table에서 factor 컬럼을 찾을 수 없습니다: {self.run_table_path}"
            )

        # JSON/CSV/Excel 결과값을 숫자로 변환하고 response별로 검증합니다.
        results["Run"] = pd.to_numeric(results["Run"], errors="coerce")
        if results["Run"].isna().any():
            raise ValueError("결과 파일의 Run 컬럼에 숫자가 아닌 값이 있습니다.")
        if results["Run"].duplicated().any():
            duplicates = results.loc[
                results["Run"].duplicated(),
                "Run",
            ].tolist()
            raise ValueError(f"결과 파일에 중복 Run이 있습니다: {duplicates}")
        responses_without_values = []
        for response in response_cols:
            results[response] = pd.to_numeric(
                results[response],
                errors="coerce",
            )
            if not results[response].notna().any():
                responses_without_values.append(response)
        if responses_without_values:
            print(
                "[DOEAnalyzer] 경고: 숫자 결과가 없는 response는 "
                f"건너뜁니다: {responses_without_values}"
            )
            response_cols = [
                response
                for response in response_cols
                if response not in responses_without_values
            ]
        if not response_cols:
            raise ValueError(
                "분석 가능한 response가 하나도 없습니다.\n"
                "Response_Config와 결과 파일의 컬럼 이름 및 숫자 값을 확인하세요."
            )

        run_table["Run"] = pd.to_numeric(run_table["Run"], errors="coerce")
        if run_table["Run"].isna().any():
            raise ValueError("Run_Table의 Run 컬럼에 숫자가 아닌 값이 있습니다.")
        if run_table["Run"].duplicated().any():
            duplicates = run_table.loc[
                run_table["Run"].duplicated(),
                "Run",
            ].tolist()
            raise ValueError(f"Run_Table에 중복 Run이 있습니다: {duplicates}")

        expected_runs = set(run_table["Run"].astype(int))
        result_runs = set(results["Run"].astype(int))
        missing_runs = sorted(expected_runs - result_runs)
        unknown_runs = sorted(result_runs - expected_runs)
        if missing_runs:
            raise ValueError(
                f"결과 파일에 누락된 Run이 있습니다: {missing_runs}"
            )
        if unknown_runs:
            raise ValueError(
                f"결과 파일에 Run_Table에 없는 Run이 있습니다: {unknown_runs}"
            )
        for metadata_col in metadata_cols:
            run_table[metadata_col] = pd.to_numeric(
                run_table[metadata_col],
                errors="coerce",
            )
        for factor in factor_cols:
            run_table[factor] = pd.to_numeric(
                run_table[factor],
                errors="coerce",
            )
            if not run_table[factor].notna().any():
                raise ValueError(
                    f"factor '{factor}'에 숫자 값이 없습니다."
                )

        normalized_path = Path("results") / "normalized_results_input.xlsx"
        normalized_path.parent.mkdir(parents=True, exist_ok=True)
        results[["Run", *response_cols]].to_excel(
            normalized_path,
            index=False,
            engine="openpyxl",
        )
        print(
            "[DOEAnalyzer] 정규화된 결과 입력 저장 완료: "
            f"{normalized_path}"
        )

        # 실행 조건은 Run_Table에서, response 값은 결과 파일에서만 가져옵니다.
        merged = pd.merge(
            run_table[["Run", *metadata_cols, *factor_cols]],
            results[["Run", *response_cols]],
            on="Run",
            how="inner",
            validate="one_to_one",
        )

        print(f"[DOEAnalyzer] 병합 데이터 컬럼: {merged.columns.tolist()}")

        return (
            merged[
                [
                    "Run",
                    *metadata_cols,
                    *factor_cols,
                    *response_cols,
                ]
            ],
            factor_cols,
            response_cols,
        )

    def analyze_results(self):
        merged, factor_cols, response_cols = self._prepare_data()
        if merged.empty:
            raise ValueError("결과 파일에 유효한 데이터가 없습니다. Run 컬럼과 응답값을 확인하세요.")

        for response in response_cols:
            if not merged[response].notna().any():
                raise ValueError(
                    f"Run 기준 병합 후 결과(Response) 컬럼 '{response}'에 숫자 값이 없습니다. "
                    f"'{self.run_table_path}'와 '{self.results_path}'의 Run 값이 일치하는지 확인하세요."
                )

        main_effects = self._calculate_main_effects(
            merged,
            factor_cols,
            response_cols,
        )
        response_settings = self._response_settings(response_cols)
        best_runs = self._calculate_best_runs(
            merged,
            response_cols,
            response_settings,
        )
        desirability = self._calculate_desirability(
            merged,
            response_cols,
            response_settings,
        )
        summary = self._build_interpretation_summary(
            main_effects,
            response_cols,
        )
        effect_ranking = self._build_pareto_ranking(main_effects)
        interaction_effects = self._calculate_interaction_effects(
            merged,
            factor_cols,
            response_cols,
        )
        interaction_ranking = self._rank_interactions(interaction_effects)
        anova = self._calculate_anova(
            merged,
            factor_cols,
            response_cols,
        )
        anova_summary = self._build_anova_summary(anova, response_cols)
        summary = pd.concat(
            [summary, anova_summary],
            ignore_index=True,
        )
        report_text = self._build_report_text(
            effect_ranking,
            interaction_ranking,
            anova,
            best_runs,
            response_cols,
            response_settings,
            desirability,
        )
        self._save_pareto_plots(effect_ranking)

        self.analysis_summary = summary.to_dict("records")

        self._save_analysis_results(
            merged,
            main_effects,
            best_runs,
            summary,
            effect_ranking,
            interaction_effects,
            interaction_ranking,
            anova,
            desirability,
            report_text,
        )

        return self.analysis_output_path

    def _save_analysis_results(
        self,
        merged,
        main_effects,
        best_runs,
        summary,
        effect_ranking,
        interaction_effects,
        interaction_ranking,
        anova,
        desirability,
        report_text,
    ):
        """분석 결과를 Excel 파일로 저장"""
        output_dir = Path("results")
        output_dir.mkdir(parents=True, exist_ok=True)
        output_path = output_dir / "doe_analysis_results.xlsx"

        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            merged.to_excel(writer, sheet_name="Merged_Data", index=False)
            main_effects.to_excel(writer, sheet_name="Main_Effects", index=False)
            effect_ranking.to_excel(
                writer,
                sheet_name="Effect_Ranking",
                index=False,
            )
            interaction_effects.to_excel(
                writer,
                sheet_name="Interaction_Effects",
                index=False,
            )
            interaction_ranking.to_excel(
                writer,
                sheet_name="Interaction_Ranking",
                index=False,
            )
            anova.to_excel(writer, sheet_name="ANOVA", index=False)
            desirability.to_excel(
                writer,
                sheet_name="Desirability_Analysis",
                index=False,
            )
            best_runs.to_excel(writer, sheet_name="Best_Run", index=False)
            summary.to_excel(writer, sheet_name="Summary", index=False)
            report_text.to_excel(writer, sheet_name="Report_Text", index=False)

            for worksheet in writer.sheets.values():
                self._format_report_sheet(worksheet)

        self.analysis_output_path = str(output_path)
        print(f"[DOEAnalyzer] 분석 보고서 저장 완료: {self.analysis_output_path}")

    def _calculate_main_effects(self, merged, factor_cols, response_cols):
        """각 팩터의 low/high 평균과 효과 계산"""
        rows = []
        for response in response_cols:
            if response not in merged.columns:
                continue
            for factor in factor_cols:
                if factor not in merged.columns:
                    continue
                valid_data = merged[[factor, response]].dropna()
                if valid_data.empty:
                    continue

                grouped = valid_data.groupby(factor)[response].mean().dropna()
                if len(grouped) < 2:
                    continue

                sorted_items = sorted(grouped.items(), key=lambda x: x[0])
                _, low_mean = sorted_items[0]
                _, high_mean = sorted_items[-1]
                rows.append(
                    {
                        "response_name": response,
                        "factor_name": factor,
                        "low_mean": low_mean,
                        "high_mean": high_mean,
                        "effect": high_mean - low_mean,
                    }
                )
        return pd.DataFrame(
            rows,
            columns=[
                "response_name",
                "factor_name",
                "low_mean",
                "high_mean",
                "effect",
            ],
        )

    def _response_settings(self, response_cols):
        """response별 goal과 target_value 설정을 반환합니다."""
        settings = {}
        config_by_name = {}
        if not self.response_config.empty:
            config_by_name = {
                str(row["response_name"]): row
                for _, row in self.response_config.iterrows()
            }

        for response in response_cols:
            row = config_by_name.get(response)
            goal = (
                str(row.get("goal", "maximize")).lower()
                if row is not None
                else "maximize"
            )
            if goal not in {"maximize", "minimize", "target"}:
                raise ValueError(
                    f"response '{response}'의 goal '{goal}'은 지원되지 않습니다."
                )
            target_value = None
            if goal == "target":
                try:
                    target_value = float(row.get("target_value"))
                except (TypeError, ValueError, AttributeError):
                    raise ValueError(
                        f"target goal인 response '{response}'에 "
                        "숫자 target_value가 필요합니다."
                    )
            settings[response] = {
                "goal": goal,
                "target_value": target_value,
            }
        return settings

    def _calculate_best_runs(
        self,
        merged,
        response_cols,
        response_settings,
    ):
        """response goal에 따라 최적 run을 선택합니다."""
        rows = []
        for response in response_cols:
            if response not in merged.columns:
                continue
            valid_rows = merged.dropna(subset=[response])
            if valid_rows.empty:
                continue
            setting = response_settings[response]
            goal = setting["goal"]
            target_value = setting["target_value"]
            if goal == "maximize":
                best_idx = valid_rows[response].idxmax()
            elif goal == "minimize":
                best_idx = valid_rows[response].idxmin()
            else:
                distance = (
                    valid_rows[response] - target_value
                ).abs()
                best_idx = distance.idxmin()
            best_row = merged.loc[best_idx]
            rows.append(
                {
                    "response_name": response,
                    "goal": goal,
                    "target_value": target_value,
                    "best_run": int(best_row["Run"]),
                    "best_value": best_row[response],
                }
            )
        return pd.DataFrame(
            rows,
            columns=[
                "response_name",
                "goal",
                "target_value",
                "best_run",
                "best_value",
            ],
        )

    @staticmethod
    def _calculate_desirability(
        merged,
        response_cols,
        response_settings,
    ):
        """response별 정규화와 desirability를 계산하고 run을 종합 순위화합니다."""
        metadata_cols = [
            col
            for col in ["Run", "Standard_Order", "Randomized_Order"]
            if col in merged.columns
        ]
        result = merged[metadata_cols].copy()
        desirability_cols = []

        for response in response_cols:
            values = merged[response].astype(float)
            minimum = values.min()
            maximum = values.max()
            goal = response_settings[response]["goal"]
            target = response_settings[response]["target_value"]

            if maximum == minimum:
                normalized = pd.Series(
                    1.0,
                    index=values.index,
                    dtype=float,
                )
                if goal == "target" and minimum != target:
                    normalized[:] = 0.0
            elif goal == "maximize":
                normalized = (values - minimum) / (maximum - minimum)
            elif goal == "minimize":
                normalized = (maximum - values) / (maximum - minimum)
            else:
                max_distance = max(
                    abs(minimum - target),
                    abs(maximum - target),
                )
                if max_distance == 0:
                    normalized = pd.Series(
                        1.0,
                        index=values.index,
                        dtype=float,
                    )
                else:
                    normalized = (
                        1.0 - (values - target).abs() / max_distance
                    )

            normalized = normalized.clip(lower=0.0, upper=1.0)
            normalized_col = f"{response}_Normalized"
            desirability_col = f"{response}_Desirability"
            result[normalized_col] = normalized
            result[desirability_col] = normalized
            desirability_cols.append(desirability_col)

        if desirability_cols:
            product = result[desirability_cols].prod(axis=1)
            count = len(desirability_cols)
            result["Desirability"] = product.pow(1.0 / count)
        else:
            result["Desirability"] = None
        result["Overall_Score"] = result["Desirability"] * 100.0
        result["Overall_Rank"] = (
            result["Overall_Score"]
            .rank(method="min", ascending=False)
            .astype("Int64")
        )
        return result.sort_values(
            ["Overall_Rank", "Run"],
            na_position="last",
        ).reset_index(drop=True)

    def _build_interpretation_summary(self, main_effects, response_cols):
        """응답별로 가장 큰 주효과를 사람이 읽기 쉬운 문장으로 작성합니다."""
        rows = []
        for response in response_cols:
            response_effects = main_effects[
                main_effects["response_name"] == response
            ].dropna(subset=["effect"])
            if response_effects.empty:
                interpretation = (
                    f"No main effect could be calculated for {response}."
                )
            else:
                largest_idx = response_effects["effect"].abs().idxmax()
                largest = response_effects.loc[largest_idx]
                effect = float(largest["effect"])
                factor = largest["factor_name"]

                if effect > 0:
                    direction = "positive"
                elif effect < 0:
                    direction = "negative"
                else:
                    direction = "zero"

                interpretation = (
                    f"{factor} showed the largest {direction} effect "
                    f"on {response} (effect = {effect:.6g})."
                )

            rows.append(
                {
                    "response_name": response,
                    "interpretation": interpretation,
                }
            )

        return pd.DataFrame(
            rows,
            columns=["response_name", "interpretation"],
        )

    def _build_pareto_ranking(self, main_effects):
        """응답별 팩터를 절대 효과 크기 순으로 정렬합니다."""
        rows = []
        response_names = main_effects["response_name"].dropna().unique()

        for response in response_names:
            ranking = main_effects[
                main_effects["response_name"] == response
            ][["factor_name", "effect"]].dropna(subset=["effect"]).copy()

            ranking["Absolute_Effect"] = ranking["effect"].abs()
            ranking = ranking.sort_values(
                "Absolute_Effect",
                ascending=False,
            ).reset_index(drop=True)
            ranking["Rank"] = range(1, len(ranking) + 1)

            for _, row in ranking.iterrows():
                rows.append(
                    {
                        "Response": response,
                        "Factor": row["factor_name"],
                        "Effect": row["effect"],
                        "Absolute_Effect": row["Absolute_Effect"],
                        "Rank": int(row["Rank"]),
                    }
                )

        return pd.DataFrame(
            rows,
            columns=[
                "Response",
                "Factor",
                "Effect",
                "Absolute_Effect",
                "Rank",
            ],
        )

    def _calculate_interaction_effects(
        self,
        merged,
        factor_cols,
        response_cols,
    ):
        """두 factor의 low/high 조합으로 2요인 상호작용 효과를 계산합니다."""
        rows = []
        for response in response_cols:
            for factor_a, factor_b in combinations(factor_cols, 2):
                valid = merged[
                    [factor_a, factor_b, response]
                ].dropna()
                if valid.empty:
                    continue

                a_low = valid[factor_a].min()
                a_high = valid[factor_a].max()
                b_low = valid[factor_b].min()
                b_high = valid[factor_b].max()
                if a_low == a_high or b_low == b_high:
                    continue

                edge_data = valid[
                    valid[factor_a].isin([a_low, a_high])
                    & valid[factor_b].isin([b_low, b_high])
                ].copy()
                if edge_data.empty:
                    continue

                a_code = edge_data[factor_a].map(
                    {a_low: -1, a_high: 1}
                )
                b_code = edge_data[factor_b].map(
                    {b_low: -1, b_high: 1}
                )
                edge_data["_interaction_code"] = a_code * b_code
                grouped = edge_data.groupby("_interaction_code")[
                    response
                ].mean()
                if -1 not in grouped.index or 1 not in grouped.index:
                    continue

                negative_mean = float(grouped.loc[-1])
                positive_mean = float(grouped.loc[1])
                effect = positive_mean - negative_mean
                rows.append(
                    {
                        "response_name": response,
                        "factor_a": factor_a,
                        "factor_b": factor_b,
                        "interaction_name": f"{factor_a}×{factor_b}",
                        "negative_mean": negative_mean,
                        "positive_mean": positive_mean,
                        "effect": effect,
                    }
                )

        return pd.DataFrame(
            rows,
            columns=[
                "response_name",
                "factor_a",
                "factor_b",
                "interaction_name",
                "negative_mean",
                "positive_mean",
                "effect",
            ],
        )

    @staticmethod
    def _rank_interactions(interaction_effects):
        """response별 상호작용 효과를 절대값 기준으로 정렬합니다."""
        rows = []
        if interaction_effects.empty:
            return pd.DataFrame(
                columns=[
                    "response_name",
                    "interaction_name",
                    "effect",
                    "absolute_effect",
                    "rank",
                ]
            )

        for response, group in interaction_effects.groupby(
            "response_name"
        ):
            ranking = group.copy()
            ranking["absolute_effect"] = ranking["effect"].abs()
            ranking = ranking.sort_values(
                "absolute_effect",
                ascending=False,
            ).reset_index(drop=True)
            ranking["rank"] = range(1, len(ranking) + 1)
            rows.extend(
                ranking[
                    [
                        "response_name",
                        "interaction_name",
                        "effect",
                        "absolute_effect",
                        "rank",
                    ]
                ].to_dict("records")
            )
        return pd.DataFrame(rows)

    def _calculate_anova(self, merged, factor_cols, response_cols):
        """response별 주효과 OLS 모델과 Type II ANOVA를 계산합니다."""
        rows = []
        for response in response_cols:
            model_data = merged[
                [*factor_cols, response]
            ].dropna()
            if len(model_data) <= len(factor_cols) + 1:
                rows.append(
                    {
                        "response_name": response,
                        "factor": "ANOVA 계산 불가",
                        "sum_sq": None,
                        "df": None,
                        "F": None,
                        "p_value": None,
                        "note": "잔차 자유도를 확보할 데이터가 부족합니다.",
                    }
                )
                continue

            quoted_factors = [
                f'Q("{self._escape_formula_name(factor)}")'
                for factor in factor_cols
            ]
            formula = (
                f'Q("{self._escape_formula_name(response)}") ~ '
                + " + ".join(quoted_factors)
            )
            try:
                model = smf.ols(formula=formula, data=model_data).fit()
                table = sm.stats.anova_lm(model, typ=2)
            except Exception as exc:
                rows.append(
                    {
                        "response_name": response,
                        "factor": "ANOVA 계산 불가",
                        "sum_sq": None,
                        "df": None,
                        "F": None,
                        "p_value": None,
                        "note": str(exc),
                    }
                )
                continue

            for term, values in table.iterrows():
                factor_name = self._formula_term_to_name(term)
                rows.append(
                    {
                        "response_name": response,
                        "factor": factor_name,
                        "sum_sq": values.get("sum_sq"),
                        "df": values.get("df"),
                        "F": values.get("F"),
                        "p_value": values.get("PR(>F)"),
                        "note": "",
                    }
                )

        return pd.DataFrame(
            rows,
            columns=[
                "response_name",
                "factor",
                "sum_sq",
                "df",
                "F",
                "p_value",
                "note",
            ],
        )

    @staticmethod
    def _escape_formula_name(name):
        return str(name).replace("\\", "\\\\").replace('"', '\\"')

    @staticmethod
    def _formula_term_to_name(term):
        if term == "Residual":
            return "Residual"
        match = re.fullmatch(r'Q\("(.*)"\)', str(term))
        return match.group(1) if match else str(term)

    @staticmethod
    def _build_anova_summary(anova, response_cols):
        rows = []
        for response in response_cols:
            response_anova = anova[
                (anova["response_name"] == response)
                & (anova["factor"] != "Residual")
            ].dropna(subset=["p_value"])
            significant = response_anova[
                response_anova["p_value"] < 0.05
            ].sort_values("p_value")
            if significant.empty:
                interpretation = (
                    f"{response}: ANOVA에서 p < 0.05인 주효과가 "
                    "확인되지 않았습니다."
                )
            else:
                top = significant.iloc[0]
                interpretation = (
                    f"{response}: {top['factor']}가 가장 유의한 주효과이며 "
                    f"p-value={top['p_value']:.6g}입니다."
                )
            rows.append(
                {
                    "response_name": response,
                    "interpretation": interpretation,
                }
            )
        return pd.DataFrame(rows)

    def _save_pareto_plots(self, pareto_ranking):
        """응답별 절대 효과 막대그래프를 plots 폴더에 저장합니다."""
        plots_dir = Path("plots")
        plots_dir.mkdir(parents=True, exist_ok=True)

        for response in pareto_ranking["Response"].dropna().unique():
            plot_data = pareto_ranking[
                pareto_ranking["Response"] == response
            ].sort_values("Absolute_Effect", ascending=True)
            if plot_data.empty:
                continue

            figure_height = max(3.5, len(plot_data) * 0.6)
            fig, ax = plt.subplots(figsize=(8, figure_height))
            ax.barh(
                plot_data["Factor"],
                plot_data["Absolute_Effect"],
                color="#4C78A8",
            )
            ax.set_title(f"Pareto-style Factor Effects: {response}")
            ax.set_xlabel("Absolute Effect")
            ax.set_ylabel("Factor")
            ax.grid(axis="x", linestyle="--", alpha=0.4)
            fig.tight_layout()

            safe_response = re.sub(
                r'[<>:"/\\|?*]+',
                "_",
                str(response),
            ).strip(" .")
            if not safe_response:
                safe_response = "response"
            plot_path = plots_dir / f"pareto_{safe_response}.png"
            fig.savefig(plot_path, dpi=150, bbox_inches="tight")
            plt.close(fig)
            print(f"[DOEAnalyzer] 효과 순위 그래프 저장 완료: {plot_path}")

    def _build_report_text(
        self,
        effect_ranking,
        interaction_ranking,
        anova,
        best_runs,
        response_cols,
        response_settings,
        desirability,
    ):
        """보고서에 바로 복사할 수 있는 한글/영문 요약을 생성합니다."""
        korean_sentences = []
        english_sentences = []
        next_steps = []

        for response in response_cols:
            ranking = effect_ranking[
                effect_ranking["Response"] == response
            ].sort_values("Rank")
            best = best_runs[best_runs["response_name"] == response]
            goal = response_settings[response]["goal"]
            target_value = response_settings[response]["target_value"]
            interactions = interaction_ranking[
                interaction_ranking["response_name"] == response
            ].sort_values("rank")
            response_anova = anova[
                (anova["response_name"] == response)
                & (anova["factor"] != "Residual")
            ].dropna(subset=["p_value"])

            if not ranking.empty:
                top = ranking.iloc[0]
                direction_ko = "양의" if top["Effect"] > 0 else "음의"
                direction_en = "positive" if top["Effect"] > 0 else "negative"
                if top["Effect"] == 0:
                    direction_ko = "0에 가까운"
                    direction_en = "near-zero"

                korean_sentences.append(
                    f"{response}에는 {top['Factor']}가 가장 큰 "
                    f"{direction_ko} 주효과를 보였습니다"
                    f"(효과={top['Effect']:.6g})."
                )
                english_sentences.append(
                    f"{top['Factor']} showed the largest {direction_en} "
                    f"main effect on {response} "
                    f"(effect={top['Effect']:.6g})."
                )
                next_steps.append(
                    f"{response}: {top['Factor']}를 우선 팩터로 유지하고 "
                    "현재 low/high 범위에서 확인 실험 또는 반복 실험을 권장합니다."
                )

            if not interactions.empty:
                top_interaction = interactions.iloc[0]
                korean_sentences.append(
                    f"{response}에서 가장 큰 2요인 상호작용은 "
                    f"{top_interaction['interaction_name']}이며 "
                    f"효과는 {top_interaction['effect']:.6g}입니다."
                )
                english_sentences.append(
                    f"The strongest two-factor interaction for {response} "
                    f"was {top_interaction['interaction_name']} "
                    f"(effect={top_interaction['effect']:.6g})."
                )

            significant = response_anova[
                response_anova["p_value"] < 0.05
            ].sort_values("p_value")
            if not significant.empty:
                top_anova = significant.iloc[0]
                korean_sentences.append(
                    f"ANOVA에서는 {top_anova['factor']}가 {response}에 "
                    f"통계적으로 유의했습니다"
                    f"(p={top_anova['p_value']:.6g})."
                )
                english_sentences.append(
                    f"ANOVA identified {top_anova['factor']} as significant "
                    f"for {response} (p={top_anova['p_value']:.6g})."
                )

            if not best.empty:
                best_row = best.iloc[0]
                if goal == "maximize":
                    goal_ko = "최대화"
                    goal_en = "maximize"
                elif goal == "minimize":
                    goal_ko = "최소화"
                    goal_en = "minimize"
                else:
                    goal_ko = f"목표값 {target_value:g} 근접"
                    goal_en = f"target {target_value:g}"
                korean_sentences.append(
                    f"{response}({goal_ko})의 최적 관측값은 Run "
                    f"{int(best_row['best_run'])}에서 "
                    f"{best_row['best_value']:.6g}였습니다."
                )
                english_sentences.append(
                    f"The best observed {response} for goal '{goal_en}' was "
                    f"{best_row['best_value']:.6g} at Run "
                    f"{int(best_row['best_run'])}."
                )

        if not korean_sentences:
            korean_sentences.append("계산 가능한 주효과가 충분하지 않았습니다.")
        if not english_sentences:
            english_sentences.append(
                "There was insufficient information to calculate main effects."
            )
        if not next_steps:
            next_steps.append(
                "응답별 유효 데이터와 두 수준 이상의 팩터 조건을 확보한 뒤 "
                "추가 실험을 수행하세요."
            )

        if not desirability.empty:
            ranked = desirability.dropna(subset=["Overall_Rank"])
            if not ranked.empty:
                overall_best = ranked.sort_values(
                    ["Overall_Rank", "Run"]
                ).iloc[0]
                korean_sentences.append(
                    f"다중 response 종합 desirability 기준 최적 조건은 "
                    f"Run {int(overall_best['Run'])}이며 "
                    f"Overall_Score={overall_best['Overall_Score']:.2f}입니다."
                )
                english_sentences.append(
                    f"The best multi-response desirability was Run "
                    f"{int(overall_best['Run'])} "
                    f"(Overall_Score={overall_best['Overall_Score']:.2f})."
                )

        caution_ko = (
            "본 결과는 관측된 low/high 평균에 기반한 탐색적 주효과 요약입니다. "
            "반복 실험, 오차 추정, 상호작용 및 통계적 유의성을 별도로 검토해야 합니다."
        )
        caution_en = (
            "These results are exploratory main-effect summaries based on "
            "observed low/high means. Replication, error estimation, "
            "interactions, and statistical significance should be reviewed separately."
        )

        return pd.DataFrame(
            [
                {
                    "section": "한국어 요약",
                    "text": " ".join(korean_sentences),
                },
                {
                    "section": "영문 요약",
                    "text": " ".join(english_sentences),
                },
                {
                    "section": "권장 다음 실험",
                    "text": " ".join(next_steps),
                },
                {
                    "section": "제한사항",
                    "text": f"{caution_ko} {caution_en}",
                },
            ]
        )

    @staticmethod
    def _format_report_sheet(worksheet):
        """모든 분석 시트에 공통 보고서 서식을 적용합니다."""
        worksheet.freeze_panes = "A2"

        if worksheet.max_row >= 1 and worksheet.max_column >= 1:
            worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )

        for column_index in range(1, worksheet.max_column + 1):
            max_length = 0
            for row_index in range(1, worksheet.max_row + 1):
                cell = worksheet.cell(row=row_index, column=column_index)
                value = "" if cell.value is None else str(cell.value)
                line_length = max(
                    (len(line) for line in value.splitlines()),
                    default=0,
                )
                max_length = max(max_length, line_length)

                if row_index > 1:
                    cell.alignment = Alignment(
                        vertical="top",
                        wrap_text=len(value) > 40 or "\n" in value,
                    )

            column_letter = get_column_letter(column_index)
            worksheet.column_dimensions[column_letter].width = min(
                max(max_length + 2, 10),
                80,
            )

