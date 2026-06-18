import pandas as pd
from pyDOE3 import fullfact, fracfact, pbdesign, ccdesign, bbdesign
import json
from pathlib import Path

from cmc_templates import get_cmc_presets

"""DOE 설계 생성 모듈
여러 DOE 유형을 지원하며 Excel 또는 JSON 입력을 읽어서 실행표를 생성합니다.
"""


class DOEGenerator:
    def __init__(self, setup_path: str, output_path: str):
        self.setup_path = setup_path
        self.output_path = output_path
        self._load_setup()

    def _load_setup(self):
        """설정 파일 확장자에 따라 Excel 또는 JSON을 읽습니다."""
        setup_path = Path(self.setup_path)
        if not setup_path.is_file():
            raise FileNotFoundError(f"DOE setup file not found: {setup_path}")

        suffix = setup_path.suffix.lower()
        if suffix == ".json":
            self._load_json_setup(setup_path)
        elif suffix == ".xlsx":
            self._load_excel_setup(setup_path)
        else:
            raise ValueError(
                f"Unsupported DOE setup format: {setup_path}. Use .json or .xlsx"
            )

    def _load_excel_setup(self, setup_path: Path):
        """기존 Excel 설정 파일을 읽습니다."""
        print(f"[DOEGenerator] Reading Excel setup: {setup_path}")
        self.setup = pd.read_excel(
            setup_path,
            sheet_name="Setup",
            engine="openpyxl",
        )
        self.factors = pd.read_excel(
            setup_path,
            sheet_name="Factors",
            engine="openpyxl",
        )
        self.responses = pd.read_excel(
            setup_path,
            sheet_name="Responses",
            engine="openpyxl",
        )
        self.cmc_presets = pd.read_excel(
            setup_path,
            sheet_name="CMC_Presets",
            engine="openpyxl",
        )
        print(f"[DOEGenerator] Excel setup loaded successfully: {setup_path}")

    def _load_json_setup(self, setup_path: Path):
        """DRM 영향을 받지 않는 JSON 설정 파일을 읽습니다."""
        print(f"[DOEGenerator] Reading JSON setup: {setup_path}")
        try:
            with setup_path.open("r", encoding="utf-8-sig") as file:
                data = json.load(file)
        except json.JSONDecodeError as exc:
            raise ValueError(
                f"Invalid JSON in DOE setup file '{setup_path}': {exc}"
            ) from exc

        design = data.get("design")
        factors = data.get("factors")
        responses = data.get("responses")

        if not isinstance(design, dict):
            raise ValueError("JSON setup must contain a 'design' object.")
        if not isinstance(factors, list) or not factors:
            raise ValueError("JSON setup must contain a non-empty 'factors' list.")
        if not isinstance(responses, list) or not responses:
            raise ValueError("JSON setup must contain a non-empty 'responses' list.")
        if not design.get("design_type"):
            raise ValueError("JSON setup design must include 'design_type'.")

        self.setup = pd.DataFrame([design])
        self.factors = pd.DataFrame(factors)
        self.responses = pd.DataFrame(responses)
        self.cmc_presets = get_cmc_presets()

        self._validate_setup_columns()
        print(f"[DOEGenerator] JSON setup loaded successfully: {setup_path}")

    def _validate_setup_columns(self):
        """실행표 생성에 필요한 JSON 필드를 확인합니다."""
        factor_columns = {"factor_name", "low", "high"}
        response_columns = {"response_name"}
        missing_factors = factor_columns - set(self.factors.columns)
        missing_responses = response_columns - set(self.responses.columns)

        if missing_factors:
            raise ValueError(
                "JSON factors are missing required fields: "
                + ", ".join(sorted(missing_factors))
            )
        if missing_responses:
            raise ValueError(
                "JSON responses are missing required fields: "
                + ", ".join(sorted(missing_responses))
            )

    def _create_factor_levels(self):
        """요인 low/center/high 값을 기준으로 코딩 값 생성"""
        coded_levels = []
        for _, row in self.factors.iterrows():
            low = row.get("low")
            high = row.get("high")
            center = row.get("center")
            coded_levels.append((low, high))
        return coded_levels

    def _build_run_table(self, design_type: str, num_factors: int):
        """주어진 디자인에 따라 run table 생성"""
        design_type = (
            design_type.strip().lower().replace("_", " ").replace("-", " ")
        )
        design_type = " ".join(design_type.split())
        if design_type == "full factorial":
            runs = fullfact([2] * num_factors)
        elif design_type == "fractional factorial":
            runs = fracfact("a b c") if num_factors == 3 else fullfact([2] * num_factors)
        elif design_type in ["plackett burman", "plackett-burman"]:
            runs = pbdesign(num_factors)
        elif design_type == "central composite":
            runs = ccdesign(num_factors, center=(1, 1))
        elif design_type in ["box behnken", "box-behnken"]:
            runs = bbdesign(num_factors)
        else:
            raise ValueError(f"Unsupported design type: {design_type}")

        return self._normalize_runs(runs)

    def _normalize_runs(self, runs):
        """0/1 값을 -1/1로 변환하여 일관된 코딩을 보장"""
        unique_values = pd.unique(runs.ravel())
        if set(unique_values).issubset({0, 1}):
            runs = 2 * runs - 1
        return runs

    def create_run_table(self):
        design_type = str(self.setup.loc[0, "design_type"]).strip()
        num_factors = len(self.factors)
        runs = self._build_run_table(design_type, num_factors)

        factor_names = self.factors["factor_name"].tolist()
        run_df = pd.DataFrame(runs, columns=factor_names)
        for factor_name, (_, factor) in zip(factor_names, self.factors.iterrows()):
            low = factor["low"]
            high = factor["high"]
            center = factor.get("center")
            if pd.isna(center):
                center = (low + high) / 2
            half_range = (high - low) / 2
            run_df[factor_name] = center + run_df[factor_name] * half_range
        run_df.index = range(1, len(run_df) + 1)

        factor_coding = self.factors.copy()
        factor_coding["coded_low"] = -1
        factor_coding["coded_high"] = 1

        result_input = pd.DataFrame(
            columns=["Run", *self.responses["response_name"].tolist()]
        )
        result_input["Run"] = range(1, len(run_df) + 1)

        analysis_template = pd.DataFrame(
            {
                "metric": ["main_effects", "interaction_effects", "linear_model", "anova_table", "predicted_best"],
                "notes": ["", "", "", "", ""],
            }
        )

        output_path = Path(self.output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            run_df.to_excel(writer, sheet_name="Run_Table", index_label="Run")
            factor_coding.to_excel(writer, sheet_name="Factor_Coding", index=False)
            result_input.to_excel(writer, sheet_name="Result_Input", index=False)
            analysis_template.to_excel(writer, sheet_name="Analysis_Template", index=False)

        # 결과 템플릿 생성 (JSON은 입력용, Excel/CSV는 조회 및 호환용)
        self._create_results_templates(run_df)

        return str(output_path)

    def _create_results_templates(self, run_df):
        """결과 입력용 템플릿을 xlsx, csv, json 포맷으로 생성"""
        results_template = pd.DataFrame()
        results_template["Run"] = range(1, len(run_df) + 1)
        
        # Responses 시트에서 response_name 컬럼 추출
        for _, row in self.responses.iterrows():
            results_template[row["response_name"]] = ""
        
        # 사용자 편집용 JSON과 조회용 Excel 템플릿을 input 폴더에 생성
        input_dir = Path("input")
        input_dir.mkdir(parents=True, exist_ok=True)
        xlsx_path = input_dir / "results_template.xlsx"
        csv_path = input_dir / "results_template.csv"
        json_path = input_dir / "results_template.json"
        
        # xlsx 파일로 저장
        with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
            results_template.to_excel(writer, sheet_name="Results", index=False)
        
        # csv 파일로 저장
        results_template.to_csv(csv_path, index=False, encoding="utf-8-sig")
        
        # json 파일로 저장 (Run 번호만 포함된 빈 템플릿)
        json_template = []
        for run_num in range(1, len(run_df) + 1):
            record = {"Run": run_num}
            for _, response_row in self.responses.iterrows():
                record[response_row["response_name"]] = None
            json_template.append(record)
        
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(json_template, f, indent=2, ensure_ascii=False)

        print(f"[DOEGenerator] JSON results template: {json_path}")
        print(f"[DOEGenerator] Excel viewing template: {xlsx_path}")

