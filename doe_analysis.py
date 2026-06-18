import pandas as pd
from pathlib import Path
import json
import re

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

"""DOE 분석 모듈
결과 데이터를 읽고 주효과, 상호작용, 회귀 모델, ANOVA 를 수행합니다.
"""


class DOEAnalyzer:
    def __init__(self, run_table_path: str, results_path: str):
        self.run_table_path = run_table_path
        self.results_path = results_path
        self.run_table = self._read_excel_sheet(run_table_path, "Run_Table")
        self.results = self._read_results(results_path)

    def _read_excel_sheet(self, file_path: str, sheet_name: str):
        """Excel 워크북을 openpyxl 엔진으로 확인한 뒤 지정 시트를 읽습니다."""
        path = Path(file_path)
        print(f"[DOEAnalyzer] Reading Excel file: {path}")

        if not path.is_file():
            message = f"Excel file not found: {path}"
            print(f"[DOEAnalyzer] Workbook load failed: {message}")
            raise FileNotFoundError(message)

        try:
            with pd.ExcelFile(path, engine="openpyxl") as workbook:
                sheet_names = workbook.sheet_names
                print(f"[DOEAnalyzer] Sheet names found: {sheet_names}")

                if sheet_name not in sheet_names:
                    raise ValueError(
                        f"Required sheet '{sheet_name}' was not found in {path}. "
                        f"Available sheets: {sheet_names}"
                    )

                data = pd.read_excel(
                    path,
                    sheet_name=sheet_name,
                    engine="openpyxl",
                )

            print(
                f"[DOEAnalyzer] Workbook loaded successfully: "
                f"{path} (sheet: {sheet_name})"
            )
            return data
        except Exception as exc:
            print(f"[DOEAnalyzer] Workbook load failed: {path}")
            print(f"[DOEAnalyzer] Error: {exc}")
            raise ValueError(
                f"Failed to load Excel workbook '{path}' with openpyxl: {exc}"
            ) from exc

    def _read_results(self, results_path: str):
        """결과 파일을 읽음 (.xlsx, .csv, .json 지원)
        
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
            print(f"[DOEAnalyzer] Reading CSV results file: {path}")
            if not path.is_file():
                raise FileNotFoundError(f"Results file not found: {path}")
            
            # 시도할 인코딩 목록
            encodings = ["utf-8-sig", "utf-8", "cp949", "euc-kr"]
            results = None
            successful_encoding = None
            
            for encoding in encodings:
                try:
                    results = pd.read_csv(path, encoding=encoding)
                    successful_encoding = encoding
                    print(f"[DOEAnalyzer] CSV encoding: {encoding}")
                    print(f"[DOEAnalyzer] Results file loaded successfully: {path}")
                    return results
                except (UnicodeDecodeError, LookupError) as e:
                    print(f"[DOEAnalyzer] Failed with encoding '{encoding}': {str(e)[:50]}")
                    continue
            
            # 모든 인코딩이 실패한 경우
            raise ValueError(
                f"Failed to load CSV results file '{path}' with any supported encoding. "
                f"Tried: {encodings}"
            )
        elif suffix == ".xlsx":
            return self._read_excel_sheet(path, "Results")
        elif suffix == ".json":
            print(f"[DOEAnalyzer] Reading JSON results file: {path}")
            if not path.is_file():
                raise FileNotFoundError(f"Results file not found: {path}")
            try:
                with open(path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                # JSON을 DataFrame으로 변환 (리스트 또는 딕셔너리 형식 지원)
                if isinstance(data, list):
                    results = pd.DataFrame(data)
                elif isinstance(data, dict):
                    results = pd.DataFrame([data])
                else:
                    raise ValueError(f"Invalid JSON format. Expected list or dict, got {type(data)}")
                print(f"[DOEAnalyzer] Results file loaded successfully: {path}")
                return results
            except json.JSONDecodeError as e:
                print(f"[DOEAnalyzer] Failed to parse JSON: {e}")
                raise ValueError(f"Invalid JSON format in '{path}': {e}") from e
            except Exception as e:
                print(f"[DOEAnalyzer] Results file load failed: {path}")
                print(f"[DOEAnalyzer] Error: {e}")
                raise ValueError(f"Failed to load JSON results file '{path}': {e}") from e
        else:
            raise ValueError(
                f"Unsupported results file format: {path}. Use .csv, .xlsx, or .json"
            )


    def _prepare_data(self):
        """결과와 run table을 Run 컬럼으로 병합하여 회귀 분석용 데이터 준비"""
        results = self.results.copy()
        run_table = self.run_table.copy()

        if "Run" not in results.columns:
            results.insert(0, "Run", range(1, len(results) + 1))
        if "Run" not in run_table.columns:
            raise ValueError(
                f"Run_Table sheet in '{self.run_table_path}' has no 'Run' column."
            )

        # response는 결과 파일에서만 식별합니다.
        response_cols = [col for col in results.columns if col != "Run"]
        if not response_cols:
            raise ValueError(
                f"No response columns found in results file: {self.results_path}"
            )

        # Run_Table에 동일 이름의 빈 response 컬럼이 있어도 분석에서 제외합니다.
        factor_cols = [
            col
            for col in run_table.columns
            if col != "Run" and col not in response_cols
        ]
        if not factor_cols:
            raise ValueError(
                f"No factor columns found in Run_Table: {self.run_table_path}"
            )

        # JSON/CSV/Excel 결과값을 숫자로 변환하고 response별로 검증합니다.
        results["Run"] = pd.to_numeric(results["Run"], errors="coerce")
        for response in response_cols:
            results[response] = pd.to_numeric(
                results[response],
                errors="coerce",
            )
            if not results[response].notna().any():
                raise ValueError(
                    f"Response column '{response}' has no numeric values "
                    f"in results file: {self.results_path}"
                )

        run_table["Run"] = pd.to_numeric(run_table["Run"], errors="coerce")
        for factor in factor_cols:
            run_table[factor] = pd.to_numeric(
                run_table[factor],
                errors="coerce",
            )

        # 실행 조건은 Run_Table에서, response 값은 결과 파일에서만 가져옵니다.
        merged = pd.merge(
            run_table[["Run", *factor_cols]],
            results[["Run", *response_cols]],
            on="Run",
            how="inner",
            validate="one_to_one",
        )

        print(f"[DOEAnalyzer] Merged_Data columns: {merged.columns.tolist()}")

        return (
            merged[["Run", *factor_cols, *response_cols]],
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
                    f"Response column '{response}' has no numeric values "
                    "after merging by Run. Check that Run values match between "
                    f"'{self.run_table_path}' and '{self.results_path}'."
                )

        main_effects = self._calculate_main_effects(
            merged,
            factor_cols,
            response_cols,
        )
        best_runs = self._calculate_best_runs(merged, response_cols)
        summary = self._build_interpretation_summary(
            main_effects,
            response_cols,
        )
        effect_ranking = self._build_pareto_ranking(main_effects)
        report_text = self._build_report_text(
            effect_ranking,
            best_runs,
            response_cols,
        )
        self._save_pareto_plots(effect_ranking)

        self.analysis_summary = summary.to_dict("records")

        self._save_analysis_results(
            merged,
            main_effects,
            best_runs,
            summary,
            effect_ranking,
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
            best_runs.to_excel(writer, sheet_name="Best_Run", index=False)
            summary.to_excel(writer, sheet_name="Summary", index=False)
            report_text.to_excel(writer, sheet_name="Report_Text", index=False)

            for worksheet in writer.sheets.values():
                self._format_report_sheet(worksheet)

        self.analysis_output_path = str(output_path)
        print(f"[DOEAnalyzer] Analysis output saved: {self.analysis_output_path}")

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

    def _calculate_best_runs(self, merged, response_cols):
        """각 response별 최고 run을 선택"""
        rows = []
        for response in response_cols:
            if response not in merged.columns:
                continue
            valid_rows = merged.dropna(subset=[response])
            if valid_rows.empty:
                continue
            best_idx = valid_rows[response].idxmax()
            best_row = merged.loc[best_idx]
            rows.append(
                {
                    "response_name": response,
                    "best_run": int(best_row["Run"]),
                    "best_value": best_row[response],
                }
            )
        return pd.DataFrame(
            rows,
            columns=["response_name", "best_run", "best_value"],
        )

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
            print(f"[DOEAnalyzer] Pareto plot saved: {plot_path}")

    def _build_report_text(self, effect_ranking, best_runs, response_cols):
        """보고서에 바로 복사할 수 있는 한글/영문 요약을 생성합니다."""
        korean_sentences = []
        english_sentences = []
        next_steps = []

        for response in response_cols:
            ranking = effect_ranking[
                effect_ranking["Response"] == response
            ].sort_values("Rank")
            best = best_runs[best_runs["response_name"] == response]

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

            if not best.empty:
                best_row = best.iloc[0]
                korean_sentences.append(
                    f"{response}의 최고 관측값은 Run "
                    f"{int(best_row['best_run'])}에서 "
                    f"{best_row['best_value']:.6g}였습니다."
                )
                english_sentences.append(
                    f"The highest observed {response} was "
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
                    "section": "Korean summary",
                    "text": " ".join(korean_sentences),
                },
                {
                    "section": "English summary",
                    "text": " ".join(english_sentences),
                },
                {
                    "section": "Recommended next experiment",
                    "text": " ".join(next_steps),
                },
                {
                    "section": "Limitations",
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

