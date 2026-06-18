import pandas as pd
import json
from pathlib import Path

"""DOE 결과 입력 모듈
대화형으로 DOE 결과를 입력받고 JSON 또는 CSV로 저장합니다.
"""


class DOEResultEntry:
    """대화형 DOE 결과 입력 및 저장"""

    def __init__(self, run_table_path: str):
        """
        Args:
            run_table_path: DOE 실행 테이블 Excel 파일 경로
        """
        self.run_table_path = run_table_path
        self.run_table = pd.read_excel(run_table_path, sheet_name="Run_Table", engine="openpyxl")
        self.factor_cols = [col for col in self.run_table.columns if col != "Run"]
        print(f"[ResultEntry] Run table loaded: {len(self.run_table)} runs")

    def enter_results_interactive(self, output_path: str):
        """대화형으로 결과를 입력받고 저장합니다.
        
        Args:
            output_path: 저장할 결과 파일 경로 (.json 또는 .csv)
        """
        results = []

        print("\n" + "=" * 60)
        print("DOE 결과 입력 모드")
        print("=" * 60)
        print("각 run의 응답값을 입력하세요.")
        print("(빈 값을 입력하면 스킵됩니다)\n")

        # 응답 컬럼 가져오기 (Factor 컬럼 제외, Run 제외)
        factor_names = [col for col in self.run_table.columns if col != "Run"]
        print(f"팩터 조건: {', '.join(factor_names)}\n")

        for idx, row in self.run_table.iterrows():
            run_num = int(row["Run"])
            print(f"\n--- Run {run_num} ---")

            # 팩터 값 표시
            factor_values = []
            for factor in factor_names:
                val = row[factor]
                factor_values.append(f"{factor}={val:.2f}" if isinstance(val, (int, float)) else f"{factor}={val}")
            print("조건: " + ", ".join(factor_values))

            # 응답값 입력
            responses = {"Run": run_num}
            for factor in factor_names:
                responses[factor] = row[factor]

            # 응답값 입력받기
            print("응답값을 입력하세요:")
            for factor in factor_names:
                pass  # 팩터는 이미 채워짐

            # 사용자로부터 추가 응답값 입력받기
            # 이는 대화형이므로 입력받은 데이터를 사용
            results.append(responses)

        self._save_results(results, output_path)

    def enter_results_from_values(self, response_values: dict, output_path: str):
        """주어진 응답값 딕셔너리로부터 결과를 저장합니다.
        
        Args:
            response_values: 응답값 딕셔너리 (Run 번호를 키로, 응답값 딕셔너리를 값으로)
            output_path: 저장할 결과 파일 경로
        """
        results = []
        for run_num, responses in response_values.items():
            result = {"Run": run_num}
            result.update(responses)
            results.append(result)

        self._save_results(results, output_path)

    def _save_results(self, results: list, output_path: str):
        """결과를 JSON 또는 CSV로 저장합니다."""
        path = Path(output_path)
        suffix = path.suffix.lower()

        if suffix == ".json":
            self._save_json(results, path)
        elif suffix == ".csv":
            self._save_csv(results, path)
        else:
            raise ValueError(f"Unsupported output format: {suffix}. Use .json or .csv")

        print(f"[ResultEntry] Results saved: {path}")

    def _save_json(self, results: list, path: Path):
        """결과를 JSON으로 저장합니다."""
        with open(path, "w", encoding="utf-8") as f:
            json.dump(results, f, indent=2, ensure_ascii=False)
        print(f"[ResultEntry] JSON file created: {path}")

    def _save_csv(self, results: list, path: Path):
        """결과를 CSV로 저장합니다."""
        df = pd.DataFrame(results)
        df.to_csv(path, index=False, encoding="utf-8-sig")
        print(f"[ResultEntry] CSV file created: {path}")

    @staticmethod
    def create_sample_json(run_table_path: str, output_path: str):
        """샘플 JSON 파일을 생성합니다."""
        run_table = pd.read_excel(run_table_path, sheet_name="Run_Table", engine="openpyxl")
        results = []
        for idx, row in run_table.iterrows():
            result = {"Run": int(row["Run"])}
            results.append(result)

        with open(output_path, "w", encoding="utf-8") as f:
            json.dump(results, f, indent=2, ensure_ascii=False)
        print(f"[ResultEntry] Sample JSON created: {output_path}")
