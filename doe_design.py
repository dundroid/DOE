import pandas as pd
from pyDOE3 import fullfact, fracfact, pbdesign, ccdesign, bbdesign
import json
import random
import math
import string
from pathlib import Path

from cmc_templates import get_cmc_presets
from json_input import load_json_input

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
            raise FileNotFoundError(f"DOE 설정 파일을 찾을 수 없습니다: {setup_path}")

        suffix = setup_path.suffix.lower()
        if suffix == ".json":
            self._load_json_setup(setup_path)
        elif suffix == ".xlsx":
            self._load_excel_setup(setup_path)
        else:
            raise ValueError(
                f"지원하지 않는 DOE 설정 형식입니다: {setup_path}. .json 또는 .xlsx를 사용하세요."
            )

    def _load_excel_setup(self, setup_path: Path):
        """기존 Excel 설정 파일을 읽습니다."""
        print(f"[DOEGenerator] Excel 설정 읽는 중: {setup_path}")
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
        self._validate_setup_columns()
        self._validate_response_goals()
        print(f"[DOEGenerator] Excel 설정 로드 완료: {setup_path}")

    def _load_json_setup(self, setup_path: Path):
        """DRM 영향을 받지 않는 JSON 설정 파일을 읽습니다."""
        print(f"[DOEGenerator] JSON 설정 읽는 중: {setup_path}")
        data = load_json_input(setup_path, "DOE 설정 JSON")

        design = data.get("design")
        factors = data.get("factors")
        responses = data.get("responses")

        if not isinstance(design, dict):
            raise ValueError("JSON 설정에는 'design' 객체가 필요합니다.")
        if not isinstance(factors, list) or not factors:
            raise ValueError("JSON 설정에는 비어 있지 않은 'factors' 목록이 필요합니다.")
        if not isinstance(responses, list) or not responses:
            raise ValueError("JSON 설정에는 비어 있지 않은 'responses' 목록이 필요합니다.")
        if not design.get("design_type"):
            raise ValueError("JSON 설정의 design에는 'design_type'이 필요합니다.")

        self.setup = pd.DataFrame([design])
        self.factors = pd.DataFrame(factors)
        self.responses = pd.DataFrame(responses)
        self.cmc_presets = get_cmc_presets()

        self._validate_setup_columns()
        self._validate_response_goals()
        print(f"[DOEGenerator] JSON 설정 로드 완료: {setup_path}")

    def _validate_setup_columns(self):
        """실행표 생성에 필요한 JSON 필드를 확인합니다."""
        factor_columns = {"factor_name", "low", "high"}
        response_columns = {"response_name"}
        missing_factors = factor_columns - set(self.factors.columns)
        missing_responses = response_columns - set(self.responses.columns)

        if missing_factors:
            raise ValueError(
                "JSON factors에 필수 필드가 없습니다: "
                + ", ".join(sorted(missing_factors))
            )
        if missing_responses:
            raise ValueError(
                "JSON responses에 필수 필드가 없습니다: "
                + ", ".join(sorted(missing_responses))
            )

        factor_names = self.factors["factor_name"].astype(str).str.strip()
        response_names = self.responses["response_name"].astype(str).str.strip()
        if (factor_names == "").any():
            raise ValueError("factor_name은 비워둘 수 없습니다.")
        if (response_names == "").any():
            raise ValueError("response_name은 비워둘 수 없습니다.")
        if factor_names.duplicated().any():
            duplicates = factor_names[factor_names.duplicated()].tolist()
            raise ValueError(f"중복 factor_name이 있습니다: {duplicates}")
        if response_names.duplicated().any():
            duplicates = response_names[response_names.duplicated()].tolist()
            raise ValueError(f"중복 response_name이 있습니다: {duplicates}")
        overlap = sorted(set(factor_names) & set(response_names))
        if overlap:
            raise ValueError(
                f"factor와 response 이름이 중복됩니다: {overlap}"
            )

        self.factors["factor_name"] = factor_names
        self.responses["response_name"] = response_names

        for index, row in self.factors.iterrows():
            factor_name = row["factor_name"]
            try:
                low = float(row["low"])
                high = float(row["high"])
                center_raw = row.get("center")
                center = (
                    (low + high) / 2
                    if pd.isna(center_raw)
                    else float(center_raw)
                )
            except (TypeError, ValueError):
                raise ValueError(
                    f"factor '{factor_name}'의 low/center/high는 숫자여야 합니다."
                )
            if not all(math.isfinite(value) for value in [low, center, high]):
                raise ValueError(
                    f"factor '{factor_name}'에 유한하지 않은 값이 있습니다."
                )
            if low >= high:
                raise ValueError(
                    f"factor '{factor_name}'는 low < high여야 합니다."
                )
            if not low <= center <= high:
                raise ValueError(
                    f"factor '{factor_name}'는 low <= center <= high여야 합니다."
                )
            self.factors.at[index, "low"] = low
            self.factors.at[index, "center"] = center
            self.factors.at[index, "high"] = high

    def _validate_response_goals(self):
        """response goal을 정규화하고 target 설정을 검증합니다."""
        if "goal" not in self.responses.columns:
            self.responses["goal"] = "maximize"
        self.responses["goal"] = (
            self.responses["goal"].fillna("maximize").astype(str).str.lower()
        )
        if "target_value" not in self.responses.columns:
            self.responses["target_value"] = None

        supported_goals = {"maximize", "minimize", "target"}
        invalid = self.responses[
            ~self.responses["goal"].isin(supported_goals)
        ]
        if not invalid.empty:
            names = invalid["response_name"].astype(str).tolist()
            raise ValueError(
                "지원하지 않는 response goal입니다. "
                f"대상: {names}, 지원값: maximize, minimize, target"
            )

        target_rows = self.responses[self.responses["goal"] == "target"]
        for _, row in target_rows.iterrows():
            try:
                float(row["target_value"])
            except (TypeError, ValueError):
                raise ValueError(
                    f"target goal인 response '{row['response_name']}'에는 "
                    "숫자 target_value가 필요합니다."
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
        design_type = self._normalize_design_type(design_type)
        self._validate_design_constraints(design_type, num_factors)
        if design_type == "full factorial":
            runs = fullfact([2] * num_factors)
        elif design_type == "fractional factorial":
            base_letters = list(string.ascii_lowercase[: num_factors - 1])
            generator = "".join(base_letters)
            expression = " ".join([*base_letters, generator])
            runs = fracfact(expression)
        elif design_type == "plackett burman":
            runs = pbdesign(num_factors)
        elif design_type == "ccd":
            runs = ccdesign(num_factors, center=(1, 1))
        elif design_type == "box behnken":
            runs = bbdesign(num_factors)
        else:
            raise ValueError(f"지원하지 않는 DOE 설계 유형입니다: {design_type}")

        return self._normalize_runs(runs)

    @staticmethod
    def _normalize_design_type(design_type):
        normalized = (
            str(design_type)
            .strip()
            .lower()
            .replace("_", " ")
            .replace("-", " ")
        )
        normalized = " ".join(normalized.split())
        aliases = {
            "full factorial": "full factorial",
            "fractional factorial": "fractional factorial",
            "plackett burman": "plackett burman",
            "central composite": "ccd",
            "central composite design": "ccd",
            "ccd": "ccd",
            "box behnken": "box behnken",
        }
        if normalized not in aliases:
            raise ValueError(
                "지원하지 않는 DOE 설계 유형입니다: "
                f"{design_type}. 지원값: full_factorial, "
                "fractional_factorial, plackett_burman, ccd, box_behnken"
            )
        return aliases[normalized]

    @staticmethod
    def _validate_design_constraints(design_type, num_factors):
        if num_factors < 1:
            raise ValueError("factor는 하나 이상 필요합니다.")
        if design_type == "full factorial" and num_factors > 12:
            raise ValueError(
                "Full Factorial은 실험 수 폭증을 방지하기 위해 "
                "최대 12개 factor를 지원합니다."
            )
        if design_type == "fractional factorial":
            if not 3 <= num_factors <= 10:
                raise ValueError(
                    "Fractional Factorial은 3~10개 factor를 지원합니다."
                )
        if design_type == "plackett burman" and not 2 <= num_factors <= 47:
            raise ValueError(
                "Plackett-Burman은 2~47개 factor를 지원합니다."
            )
        if design_type == "ccd" and not 2 <= num_factors <= 8:
            raise ValueError(
                "CCD는 2~8개의 정량 factor를 지원합니다."
            )
        if design_type == "box behnken" and not 3 <= num_factors <= 8:
            raise ValueError(
                "Box-Behnken은 3~8개의 정량 factor를 지원합니다."
            )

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

        # Run은 추적용 ID, Standard_Order는 표준 설계 순서입니다.
        run_df.insert(0, "Standard_Order", range(1, len(run_df) + 1))

        # 실제 수행 순서는 별도의 Randomized_Order로 무작위화합니다.
        randomized_order = list(range(1, len(run_df) + 1))
        random.SystemRandom().shuffle(randomized_order)
        run_df.insert(1, "Randomized_Order", randomized_order)

        randomized_run_df = (
            run_df.reset_index(names="Run")
            .sort_values("Randomized_Order")
            .reset_index(drop=True)
        )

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
            randomized_run_df.to_excel(
                writer,
                sheet_name="Randomized_Run_Table",
                index=False,
            )
            factor_coding.to_excel(writer, sheet_name="Factor_Coding", index=False)
            self.responses.to_excel(
                writer,
                sheet_name="Response_Config",
                index=False,
            )
            result_input.to_excel(writer, sheet_name="Result_Input", index=False)
            analysis_template.to_excel(writer, sheet_name="Analysis_Template", index=False)

        # 결과 템플릿 생성 (JSON은 입력용, Excel/CSV는 조회 및 호환용)
        self._create_results_templates(run_df)

        print(
            "[DOEGenerator] Run, Standard_Order, Randomized_Order를 저장했습니다."
        )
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

        print(f"[DOEGenerator] JSON 결과 템플릿: {json_path}")
        print(f"[DOEGenerator] Excel 조회용 템플릿: {xlsx_path}")

